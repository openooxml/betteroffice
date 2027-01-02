/**
 * Grid and chart pointer behaviour against the real wasm core: happy-dom has no
 * layout or canvas, so the viewport size and the 2d context are stubbed and
 * click points come from the same display-list geometry the editor hit-tests.
 *
 * Both suites live here on purpose. happy-dom registers into one shared process
 * global, so a second file with its own register/unregister pair would tear the
 * dom down under whichever suite bun happens to run second.
 */

import { hostProposalWorkbook } from './__fixtures__/hostProposalWorkbook';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, afterEach, beforeAll, describe, expect, it, mock, spyOn } from 'bun:test';
import JSZip from 'jszip';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { useEffect } from 'react';
import {
  cellRect,
  initWasm,
  isPngExportAvailable,
  openWorkbook,
  selectionAt,
} from '@betteroffice/xlsx';
import * as xlsx from '@betteroffice/xlsx';
import { XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from '@betteroffice/xlsx/collaboration';
import type {
  CellAddr,
  ChartRegion,
  GridMeta,
  SaveResult,
  Selection,
  WorkbookHandle,
  XlsxEditFailureCode,
  XlsxEditRefusal,
  XlsxEditRequest,
  XlsxEditResult,
  XlsxEditStep,
  XlsxRangeTarget,
} from '@betteroffice/xlsx';
import type { RenderResult } from '@testing-library/react';
import { isMacPlatform } from './commands/descriptors';
import { CellClipboard } from './clipboard';
import { useXlsxCommands } from './commands/hooks';
import { PeerlessWorkerCommandRefusal } from './commands/peerlessWorkerInputCoordinator';
import type {
  XlsxCommandArgs,
  XlsxCommandId,
  XlsxCommandResult,
  XlsxCommandStore,
} from './commands/types';
import { EditorToolbar } from './components/EditorToolbar';
import { columnWidthFromPx, rowHeightFromPx } from './components/SheetGrid';
import { ToolbarCommandButton } from './components/toolbar/ToolbarCommand';
import { defineXlsxPlugin, XlsxCommandAdmissionError, type XlsxPluginContext } from './index';
import {
  XlsxEditor,
  XlsxSaveRefusedError,
  type XlsxAsyncEditorProps,
  type XlsxEditorApi,
  type XlsxInThreadEditorProps,
} from './XlsxEditor';
import { editableWorkbookSessionBackend } from './worker/useEditableSessionWorkbook';
import { capturedWorkbookCommand, createTestWorkbookSession } from '../../xlsx/src/session/testHelpers';
import * as workbookLoader from '../../xlsx/src/wasm/loader';
import { XlsxWorkerEditor } from './worker/XlsxWorkerEditor';
import type { XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';
import { MOUNTED } from './__fixtures__/mounted';
import { pasteCells } from './__fixtures__/paste';
import { isClientMessage, isHostMessage } from '@betteroffice/shared/office-session/protocol';

const WASM = resolve(import.meta.dir, '../../xlsx/src/wasm/generated/xlsx_wasm_bg.wasm');
const FIXTURE = resolve(import.meta.dir, '../../xlsx/test-fixtures/sample.xlsx');
const CHART_FIXTURE = resolve(import.meta.dir, '../../xlsx/test-fixtures/charts.xlsx');
const UNDRAWABLE_FIXTURE = resolve(
  import.meta.dir,
  '../../xlsx/test-fixtures/unsupported-charts.xlsx'
);
const VIEWPORT = { width: 800, height: 600 };
const LINK_TARGET = 'https://example.com/report';
const LINK_CELL: CellAddr = { row: 5, col: 4 };

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();
// Load after happy-dom exists; a static import binds events to the pre-DOM globals.
const { act, cleanup, fireEvent, getConfig, render, waitFor, within } = await import('@testing-library/react');

function stubContext(): CanvasRenderingContext2D {
  const noop = () => {};
  return {
    save: noop,
    restore: noop,
    setTransform: noop,
    clearRect: noop,
    beginPath: noop,
    rect: noop,
    clip: noop,
    setLineDash: noop,
    moveTo: noop,
    lineTo: noop,
    quadraticCurveTo: noop,
    bezierCurveTo: noop,
    closePath: noop,
    fill: noop,
    stroke: noop,
    fillRect: noop,
    fillText: noop,
    measureText: () => ({ width: 0 }),
  } as unknown as CanvasRenderingContext2D;
}

// the stubs live on shared prototypes, so they are installed and restored
// around this file rather than leaking into every other happy-dom suite.
const LAYOUT = [
  ['clientWidth', VIEWPORT.width],
  ['clientHeight', VIEWPORT.height],
] as const;
const originalGetContext = HTMLCanvasElement.prototype.getContext;
const originalOpen = window.open;
const originalLayout = LAYOUT.map(([property]) => {
  return [property, Object.getOwnPropertyDescriptor(HTMLElement.prototype, property)] as const;
});

// no committed fixture carries a hyperlink, so the engine installs one: a
// structural op through the ops escape hatch, saved back out as workbook bytes.
function withHyperlink(bytes: Uint8Array): Uint8Array {
  const handle = openWorkbook(bytes);
  try {
    handle.applyOps([
      {
        type: 'setHyperlinks',
        sheet: 0,
        hyperlinks: [
          { range: { start: LINK_CELL, end: LINK_CELL }, external_target: LINK_TARGET },
        ],
      },
    ]);
    return handle.save();
  } finally {
    handle.dispose();
  }
}

interface Fixture {
  bytes: Uint8Array;
  grid: GridMeta;
  charts: ChartRegion[];
}

function fixtureFrom(bytes: Uint8Array): Fixture {
  const probe = openWorkbook(bytes);
  try {
    const frame = probe.displayList({ x: 0, y: 0, ...VIEWPORT });
    return { bytes, grid: frame.grid as GridMeta, charts: frame.charts ?? [] };
  } finally {
    probe.dispose();
  }
}

let plain: Fixture;
let linked: Fixture;
let charted: Fixture;
let undrawable: Fixture;
let opened: string[] = [];

beforeAll(async () => {
  HTMLCanvasElement.prototype.getContext = (() =>
    stubContext()) as unknown as HTMLCanvasElement['getContext'];
  for (const [property, value] of LAYOUT) {
    Object.defineProperty(HTMLElement.prototype, property, {
      configurable: true,
      get: () => value,
    });
  }
  window.open = ((url?: string | URL) => {
    opened.push(String(url));
    return null;
  }) as typeof window.open;
  await initWasm(new Uint8Array(readFileSync(WASM)));
  const source = new Uint8Array(readFileSync(FIXTURE));
  plain = fixtureFrom(source);
  linked = fixtureFrom(withHyperlink(source));
  charted = fixtureFrom(new Uint8Array(readFileSync(CHART_FIXTURE)));
  undrawable = fixtureFrom(new Uint8Array(readFileSync(UNDRAWABLE_FIXTURE)));
}, 30_000);

afterAll(async () => {
  HTMLCanvasElement.prototype.getContext = originalGetContext;
  window.open = originalOpen;
  for (const [property, descriptor] of originalLayout) {
    if (descriptor) Object.defineProperty(HTMLElement.prototype, property, descriptor);
  }
  // last: bun shares one process across test files, and happy-dom's fetch
  // rejects the file: urls other suites initialise their wasm from.
  await GlobalRegistrator.unregister();
});

afterEach(async () => {
  await act(async () => { cleanup(); });
  opened = [];
});

function pointAt(fixture: Fixture, addr: CellAddr): { clientX: number; clientY: number } {
  const rect = cellRect(fixture.grid, addr.row, addr.col);
  if (!rect) throw new Error(`cell ${addr.row},${addr.col} is outside the painted window`);
  return { clientX: rect.x + rect.w / 2, clientY: rect.y + rect.h / 2 };
}

async function mountEditor(
  fixture: Fixture = plain, onSave?: (bytes: Uint8Array) => void, showSheetHeaders = false,
  options: boolean | { readOnly?: boolean; fillHandle?: boolean } = true,
) {
  const settings = typeof options === 'boolean' ? { fillHandle: options } : options;
  const fillHandle = settings.fillHandle ?? true;
  const ready: { handle: WorkbookHandle | null; api: XlsxEditorApi | null } = { handle: null, api: null };
  const view = render(
    <XlsxEditor legacySyncApi experimentalWorkerOpen={false} showSheetHeaders={showSheetHeaders} fillHandle={fillHandle}
      file={fixture.bytes.slice()}
      readOnly={settings.readOnly}
      onSave={onSave}
      onReady={(api) => {
        ready.handle = api.handle;
        ready.api = api;
      }}
    />
  );
  const nameBox = () => view.getByTestId('xlsx-name-box') as HTMLInputElement;
  await waitFor(() => expect(nameBox().value).toBe('A1'), MOUNTED);
  const surface = view.getByTestId('xlsx-scroll');
  const editor = () => view.queryByTestId('xlsx-cell-editor') as HTMLInputElement | null;
  const press = (addr: CellAddr) => {
    fireEvent.mouseDown(surface, pointAt(fixture, addr));
    fireEvent.mouseUp(surface, pointAt(fixture, addr));
    fireEvent.click(surface, pointAt(fixture, addr));
  };
  return {
    view,
    surface,
    nameBox,
    editor,
    workbook: () => ready.handle!,
    api: () => ready.api!,
    reopenWith: (next: Fixture) =>
      act(async () => {
        view.rerender(
          <XlsxEditor legacySyncApi experimentalWorkerOpen={false} showSheetHeaders={showSheetHeaders} fillHandle={fillHandle}
            file={next.bytes.slice()}
            readOnly={settings.readOnly}
            onSave={onSave}
            onReady={(api) => {
              ready.handle = api.handle;
              ready.api = api;
            }}
          />
        );
      }),
    click: press,
    doubleClick: (addr: CellAddr) => {
      press(addr);
      press(addr);
      fireEvent.doubleClick(surface, pointAt(fixture, addr));
    },
    pressInEditor: (addr: CellAddr) => fireEvent.mouseDown(editor()!, pointAt(fixture, addr)),
    doubleClickInEditor: (addr: CellAddr) => {
      const target = editor()!;
      fireEvent.mouseDown(target, pointAt(fixture, addr));
      fireEvent.mouseUp(target, pointAt(fixture, addr));
      fireEvent.click(target, pointAt(fixture, addr));
      fireEvent.doubleClick(target, pointAt(fixture, addr));
    },
    type: (value: string) => fireEvent.change(editor()!, { target: { value } }),
    formula: () => (view.getByTestId('xlsx-formula-input') as HTMLInputElement).value,
    canUndo: () => {
      const undo = view.getByTestId('xlsx-undo') as HTMLButtonElement;
      return !undo.disabled && undo.getAttribute('aria-disabled') !== 'true';
    },
    outline: () => view.queryByTestId('xlsx-chart-selection'),
    handles: () => view.queryAllByTestId('xlsx-chart-resize-handle'),
    handle: (handle: string) => view.container.querySelector<HTMLElement>(`[data-handle="${handle}"]`),
    selectionBox: () => view.queryByTestId('xlsx-selection'),
    error: () => view.queryByTestId('xlsx-error'),
    outlineAt: () => {
      const box = view.getByTestId('xlsx-chart-selection');
      return {
        x: Math.round(parseFloat(box.style.left)),
        y: Math.round(parseFloat(box.style.top)),
      };
    },
  };
}

function mountWithHeaders(fixture: Fixture = plain) {
  return mountEditor(fixture, undefined, true);
}

function headerlessActiveCell(surface: HTMLElement): HTMLElement {
  const boxes = Array.from(surface.querySelectorAll<HTMLElement>('div:not([data-testid])'))
    .filter((box) => box.style.border === '2px solid #217346');
  expect(boxes).toHaveLength(1);
  return boxes[0]!;
}

// the centre of a chart's visible region, which is where the editor paints it.
function chartCenter(region: ChartRegion): { clientX: number; clientY: number } {
  return {
    clientX: region.clip.x + region.clip.w / 2,
    clientY: region.clip.y + region.clip.h / 2,
  };
}

function chartRounded(region: ChartRegion): { x: number; y: number } {
  return { x: Math.round(region.rect.x), y: Math.round(region.rect.y) };
}

function readySignal<T>(timeoutMs = MOUNTED.timeout): {
  onReady(value: T): void;
  ready(nth?: number, deliveryTimeoutMs?: number): Promise<T>;
} {
  const values: T[] = [];
  const listeners = new Set<(delivery: number, value: T) => void>();
  return {
    onReady(value) {
      values.push(value);
      for (const listener of listeners) listener(values.length, value);
    },
    ready(nth = 1, deliveryTimeoutMs = timeoutMs) {
      if (nth <= values.length) return Promise.resolve(values[nth - 1]!);
      return new Promise<T>((resolve, reject) => {
        const listener = (delivery: number, value: T) => {
          if (delivery !== nth) return;
          clearTimeout(timer);
          listeners.delete(listener);
          resolve(value);
        };
        const timer = setTimeout(() => {
          listeners.delete(listener);
          reject(new Error(`onReady was not called within ${deliveryTimeoutMs}ms`));
        }, deliveryTimeoutMs);
        listeners.add(listener);
      });
    },
  };
}

// past the window an arrow burst stays local in, so it has landed or been
// discarded by the time the assertion runs.
function settle(): Promise<void> {
  return act(async () => {
    await new Promise((resolve) => setTimeout(resolve, 400));
  });
}

async function selectChart(
  view: Awaited<ReturnType<typeof mountEditor>>,
  chart: ChartRegion
): Promise<void> {
  fireEvent.mouseDown(view.surface, chartCenter(chart));
  await waitFor(() => view.outline()!);
  fireEvent.mouseUp(window, chartCenter(chart));
}

describe('XlsxEditor grid pointer handling', () => {
  it('saves source bytes through the API after mounting and painting', async () => {
    const source = new Uint8Array(readFileSync(resolve(
      import.meta.dir,
      '../../xlsx/test-fixtures/no-edit-save.xlsx'
    )));
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    let changes = 0;
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={source.slice()}
        onChange={() => changes++}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
      />
    );
    await mounted.ready();
    await waitFor(() => expect(view.getAllByRole('gridcell').length).toBeGreaterThan(0), MOUNTED);
    expect(api!.save()).toEqual(source);
    expect(changes).toBe(0);
  });

  it('shows the column letters and row numbers for the painted frame', async () => {
    const view = await mountWithHeaders();
    const grid = view.surface.closest('[data-testid="xlsx-grid"]')!;
    expect(grid.querySelector('[data-testid="xlsx-column-headers"] > div')?.textContent).toBe('A');
    expect(grid.querySelector('[data-testid="xlsx-row-headers"] > div')?.textContent).toBe('1');
  });

  it('hides the header bands by default', async () => {
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()} />);
    await waitFor(() => expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1'), MOUNTED);
    expect(view.queryByTestId('xlsx-grid')).toBeNull();
    expect(view.queryByTestId('xlsx-column-headers')).toBeNull();
    expect(view.queryByTestId('xlsx-row-headers')).toBeNull();
  });

  it('sends no ops when a whole-sheet row boundary is dragged', async () => {
    const view = await mountWithHeaders();
    const grid = view.surface.closest('[data-testid="xlsx-grid"]')!;
    fireEvent.click(grid.querySelector('[data-testid="xlsx-grid-corner"]')!);
    await waitFor(() => expect(selectedAddresses(view))
      .toHaveLength(VIEWPORT_ROWS * VIEWPORT_COLUMNS), MOUNTED);
    const applyOps = spyOn(view.workbook(), 'applyOps');
    const band = grid.querySelector('[data-testid="xlsx-row-headers"]')!;
    const start = plain.grid.rowOffsets[1]!;
    fireEvent.pointerDown(band, { button: 0, clientX: 20, clientY: start, pointerId: 9 });
    fireEvent.pointerMove(band, { clientX: 20, clientY: start + 32, pointerId: 9 });
    fireEvent.pointerUp(band, { clientX: 20, clientY: start + 32, pointerId: 9 });
    expect(applyOps).not.toHaveBeenCalled();
  });

  // the accessible mirror reports every selected cell, so a whole-track
  // selection is visible there however far past the painted window it reaches.
  const VIEWPORT_ROWS = 31;
  const VIEWPORT_COLUMNS = 10;
  const selectedAddresses = (view: Awaited<ReturnType<typeof mountEditor>>) =>
    Array.from(view.view.queryAllByRole('gridcell', { selected: true }) as Element[],
      (cell) => (cell.textContent ?? '').split(',')[0]!.trim());

  const columnBand = (view: { surface: HTMLElement }) =>
    view.surface.closest('[data-testid="xlsx-grid"]')!
      .querySelector('[data-testid="xlsx-column-headers"]')!;

  // happy-dom reports no layout, so the band's rect starts at the origin and a
  // clientX is a band offset; a label's centre is the track's offset plus half
  // its size, which is the same geometry the existing reorder test drives.
  const columnPoint = (col: number) =>
    (plain.grid.colOffsets[col]! + plain.grid.colOffsets[col + 1]!) / 2;

  it('selects the whole column from the column header', async () => {
    const view = await mountWithHeaders();
    const grid = view.surface.closest('[data-testid="xlsx-grid"]')!;

    fireEvent.mouseDown(grid.querySelector('[data-testid="xlsx-column-headers"] [data-col="0"]')!);
    // the selection is the sheet's own row extent, not the painted window's, so
    // every painted cell in the column reads as selected.
    await waitFor(() => expect(selectedAddresses(view).length).toBe(VIEWPORT_ROWS), MOUNTED);
    expect(selectedAddresses(view).every((address) => address.startsWith('A'))).toBe(true);
    expect(selectedAddresses(view).slice(-1)[0]).toBe(`A${VIEWPORT_ROWS}`);
    expect(view.selectionBox()!.style.height).toBe(
      `${Math.round(plain.grid.rowOffsets[VIEWPORT_ROWS]!) - Math.round(plain.grid.rowOffsets[0]!)}px`);
    expect(view.selectionBox()!.style.left).toBe('0px');
    // the selected column fills its own label strongly, so the bands did see
    // the selection; only the opposite axis stays clear.
    const column = grid.querySelector<HTMLElement>('[data-testid="xlsx-column-headers"] [data-col="0"]')!;
    expect(column.style.backgroundColor).toBe('#e3e7ea');
    // a whole-column selection fills its own band, never the other axis: its row
    // extent is the whole sheet, so tinting rows would flood the row header.
    const tintedRows = Array.from(grid.querySelectorAll<HTMLElement>('[data-testid="xlsx-row-headers"] [data-row]'),
      (label) => label.style.backgroundColor).filter((fill) => fill !== '');
    expect(tintedRows).toEqual([]);
  });

  it('draws the cell selection as a snapped edge ring, not a fill', async () => {
    const view = await mountWithHeaders();
    view.click({ row: 1, col: 1 });
    const marquee = await waitFor(() => view.selectionBox()!);
    // a one-pixel inset ring, so the element keeps a zero border. happy-dom keeps the hex as
    // written; a browser serializes it as rgb(33, 115, 70).
    expect(marquee.style.boxShadow).toBe('inset 0 0 0 1px #217346');
    expect(marquee.style.border).toBe('');
    const cell = cellRect(plain.grid, 1, 1)!;
    expect(marquee.style.left).toBe(`${Math.round(cell.x)}px`);
    expect(marquee.style.top).toBe(`${Math.round(cell.y)}px`);
    expect(marquee.style.width).toBe(`${Math.round(cell.x + cell.w) - Math.round(cell.x)}px`);
    expect(marquee.style.height).toBe(`${Math.round(cell.y + cell.h) - Math.round(cell.y)}px`);
    expect(marquee.style.background).toBe('');
    expect(marquee.style.backgroundColor).toBe('');
    // one cell: the two-pixel active-cell ring straddles that same cell's
    // snapped edges, so its box grows one pixel per side, and there is no wash.
    const active = view.view.getByTestId('xlsx-active-cell');
    expect([active.style.left, active.style.top, active.style.width, active.style.height]).toEqual([
      `${Math.round(cell.x) - 1}px`, `${Math.round(cell.y) - 1}px`,
      `${Math.round(cell.x + cell.w) - Math.round(cell.x) + 2}px`,
      `${Math.round(cell.y + cell.h) - Math.round(cell.y) + 2}px`,
    ]);
    expect(active.style.boxShadow).toBe('inset 0 0 0 2px #217346');
    expect(active.style.border).toBe('');
    expect(view.view.queryAllByTestId('xlsx-selection-fill')).toEqual([]);
  });

  it('keeps the bordered selection and active-cell boxes without headers', async () => {
    const view = await mountEditor();
    view.click({ row: 1, col: 1 });
    const marquee = await waitFor(() => view.selectionBox()!);
    const cell = cellRect(plain.grid, 1, 1)!;
    expect(marquee.style.border).toBe('1px solid #217346');
    expect(marquee.style.background).toBe('rgba(33, 115, 70, 0.12)');
    expect(marquee.style.boxShadow).toBe('');
    expect(parseFloat(marquee.style.left)).toBeCloseTo(cell.x);
    expect(parseFloat(marquee.style.width)).toBeCloseTo(cell.w);
    expect(view.view.queryByTestId('xlsx-active-cell')).toBeNull();
    const active = headerlessActiveCell(view.surface);
    expect(active.style.boxShadow).toBe('');
    expect(parseFloat(active.style.left)).toBeCloseTo(cell.x);
    expect(parseFloat(active.style.height)).toBeCloseTo(cell.h);
    expect(view.view.queryAllByTestId('xlsx-selection-fill')).toEqual([]);
  });

  it('washes a range but leaves the active cell clear', async () => {
    const view = await mountWithHeaders();
    // anchor at D4 and drag back to B2, so the active cell is the range's
    // top-left corner: the wash then splits into the band under the active row
    // and the band beside the active column.
    fireEvent.mouseDown(view.surface, pointAt(plain, { row: 3, col: 3 }));
    await act(async () => {
      fireEvent.mouseMove(view.surface, { ...pointAt(plain, { row: 1, col: 1 }), buttons: 1 });
    });
    await act(async () => {
      fireEvent.mouseUp(window, pointAt(plain, { row: 1, col: 1 }));
    });
    const fills = await waitFor(() => {
      const found = view.view.queryAllByTestId('xlsx-selection-fill') as HTMLElement[];
      expect(found.length).toBe(2);
      return found;
    });
    const focus = cellRect(plain.grid, 1, 1)!;
    const range = cellRect(plain.grid, 3, 3)!;
    const [below, beside] = fills.map((fill) => ({
      left: parseFloat(fill.style.left),
      top: parseFloat(fill.style.top),
      width: parseFloat(fill.style.width),
      height: parseFloat(fill.style.height),
      background: fill.style.background,
    }));
    // the first strip starts at the active cell's bottom edge and spans the
    // whole range, so the active row itself stays clear.
    expect(below).toEqual({
      left: Math.round(focus.x),
      top: Math.round(focus.y + focus.h),
      width: Math.round(range.x + range.w) - Math.round(focus.x),
      height: Math.round(range.y + range.h) - Math.round(focus.y + focus.h),
      background: 'rgba(33, 115, 70, 0.12)',
    });
    // the second runs beside the active cell, from its right edge to the range.
    expect(beside).toEqual({
      left: Math.round(focus.x + focus.w),
      top: Math.round(focus.y),
      width: Math.round(range.x + range.w) - Math.round(focus.x + focus.w),
      height: Math.round(focus.y + focus.h) - Math.round(focus.y),
      background: 'rgba(33, 115, 70, 0.12)',
    });
    // swallowed either way: no strip may overlap the active cell's snapped rect.
    const snapped = {
      left: Math.round(focus.x),
      top: Math.round(focus.y),
      right: Math.round(focus.x + focus.w),
      bottom: Math.round(focus.y + focus.h),
    };
    const overlaps = fills.some((fill) => {
      const left = parseFloat(fill.style.left);
      const top = parseFloat(fill.style.top);
      const right = left + parseFloat(fill.style.width);
      const bottom = top + parseFloat(fill.style.height);
      return left < snapped.right && right > snapped.left
        && top < snapped.bottom && bottom > snapped.top;
    });
    expect(overlaps).toBe(false);
    // the active-cell ring snaps to the active cell's own boundaries, not the
    // range's.
    const active = view.view.getByTestId('xlsx-active-cell');
    expect(active.style.left).toBe(`${Math.round(focus.x) - 1}px`);
    expect(active.style.top).toBe(`${Math.round(focus.y) - 1}px`);
  });

  it('selects the whole row from the row header', async () => {
    const view = await mountWithHeaders();
    const grid = view.surface.closest('[data-testid="xlsx-grid"]')!;

    fireEvent.mouseDown(grid.querySelector('[data-testid="xlsx-row-headers"] [data-row="0"]')!);
    await waitFor(() => expect(selectedAddresses(view).length).toBe(VIEWPORT_COLUMNS), MOUNTED);
    expect(selectedAddresses(view)).toEqual(
      ['A1', 'B1', 'C1', 'D1', 'E1', 'F1', 'G1', 'H1', 'I1', 'J1']);
    expect(view.selectionBox()!.style.width).toBe(
      `${Math.round(plain.grid.colOffsets[VIEWPORT_COLUMNS]!) - Math.round(plain.grid.colOffsets[0]!)}px`);
    expect(view.selectionBox()!.style.height).toBe(
      `${Math.round(plain.grid.rowOffsets[1]!) - Math.round(plain.grid.rowOffsets[0]!)}px`);
  });

  it('selects the whole sheet from the corner above the row numbers', async () => {
    const view = await mountWithHeaders();
    const grid = view.surface.closest('[data-testid="xlsx-grid"]')!;
    const applyOps = spyOn(view.workbook(), 'applyOps');
    const a11y = spyOn(xlsx, 'buildA11yGrid');
    try {
      fireEvent.click(grid.querySelector('[data-testid="xlsx-grid-corner"]')!);
      // the explicit whole-sheet range reaches past the window: every painted
      // cell reads as selected, which a window-sized range would not do here.
      await waitFor(() => expect(selectedAddresses(view))
        .toHaveLength(VIEWPORT_ROWS * VIEWPORT_COLUMNS), MOUNTED);
      // the accessible mirror is handed the raw selection, so its range is the
      // sheet's own extent rather than the painted one.
      const calls = a11y.mock.calls;
      expect(calls[calls.length - 1]![1]).toEqual({
        anchor: { row: 0, col: 0 },
        focus: { row: 0, col: 0 },
        range: { top: 0, left: 0, bottom: XLSX_MAX_ROWS - 1, right: XLSX_MAX_COLUMNS - 1 },
      } satisfies Selection);
      expect(applyOps).not.toHaveBeenCalled();
    } finally {
      a11y.mockRestore();
    }
  });

  it('extends the whole-column selection from the anchor on shift', async () => {
    const view = await mountWithHeaders();
    const columns = view.surface.closest('[data-testid="xlsx-grid"]')!
      .querySelector('[data-testid="xlsx-column-headers"]')!;

    fireEvent.mouseDown(columns.querySelector('[data-col="0"]')!);
    await waitFor(() => expect(selectedAddresses(view).length).toBe(VIEWPORT_ROWS), MOUNTED);
    fireEvent.mouseDown(columns.querySelector('[data-col="2"]')!, { shiftKey: true });
    // the anchor holds at A1 and the focus moves to C1, so A:C spans the sheet.
    await waitFor(() => expect(selectedAddresses(view)[selectedAddresses(view).length - 1])
      .toBe(`C${VIEWPORT_ROWS}`), MOUNTED);
    expect(selectedAddresses(view)).toHaveLength(VIEWPORT_ROWS * 3);
    expect(selectedAddresses(view).slice(0, 3)).toEqual(['A1', 'B1', 'C1']);
  });

  it('dragging a selected column header sends no move op', async () => {
    const view = await mountWithHeaders();
    const band = view.surface.closest('[data-testid="xlsx-grid"]')!
      .querySelector('[data-testid="xlsx-column-headers"]')!;
    const applyOps = spyOn(view.workbook(), 'applyOps');
    fireEvent.mouseDown(band.querySelector('[data-col="5"]')!);
    await waitFor(() => expect(selectedAddresses(view)
      .filter((address) => address.startsWith('F'))).toHaveLength(VIEWPORT_ROWS), MOUNTED);
    // F's label centre; dropping just before H's midpoint lands the gap after G.
    const start = (plain.grid.colOffsets[5]! + plain.grid.colOffsets[6]!) / 2;
    const drop = plain.grid.colOffsets[7]! - 1;
    fireEvent.pointerDown(band.querySelector('[data-col="5"]')!, {
      button: 0, clientX: start, clientY: 5, pointerId: 1 });
    fireEvent.pointerMove(band, { clientX: drop, clientY: 5, pointerId: 1 });
    fireEvent.pointerUp(band, { clientX: drop, clientY: 5, pointerId: 1 });
    expect(applyOps).not.toHaveBeenCalled();
  });

  it('extends the whole-column selection track by track when a label is dragged', async () => {
    const view = await mountWithHeaders();
    const band = columnBand(view);
    fireEvent.mouseDown(band.querySelector('[data-col="0"]')!);
    fireEvent.mouseDown(band.querySelector('[data-col="2"]')!, { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(VIEWPORT_ROWS * 3), MOUNTED);
    const applyOps = spyOn(view.workbook(), 'applyOps');

    // D is outside A:C, so the press starts a selection drag rather than a
    // reorder; the press alone changes nothing, only crossing a track extends.
    fireEvent.pointerDown(band.querySelector('[data-col="3"]')!, {
      button: 0, clientX: columnPoint(3), clientY: 5, pointerId: 1 });
    expect(selectedAddresses(view)).toHaveLength(VIEWPORT_ROWS * 3);
    fireEvent.pointerMove(band, { clientX: columnPoint(4), clientY: 5, pointerId: 1 });
    await waitFor(() => expect(selectedAddresses(view).slice(-1)[0]).toBe(`E${VIEWPORT_ROWS}`), MOUNTED);
    expect(selectedAddresses(view)).toHaveLength(VIEWPORT_ROWS * 5);
    fireEvent.pointerMove(band, { clientX: columnPoint(5), clientY: 5, pointerId: 1 });
    fireEvent.pointerUp(band, { clientX: columnPoint(5), clientY: 5, pointerId: 1 });

    // extending from the press's own anchor spans A through F, whole tracks.
    const addresses = selectedAddresses(view);
    expect(addresses).toHaveLength(VIEWPORT_ROWS * 6);
    expect(addresses.slice(0, 6)).toEqual(['A1', 'B1', 'C1', 'D1', 'E1', 'F1']);
    expect(addresses.slice(-1)[0]).toBe(`F${VIEWPORT_ROWS}`);
    // a selection drag is not a structural edit.
    expect(applyOps).not.toHaveBeenCalled();
  });

  it('dragging a header inside a selected run sends no move op', async () => {
    const view = await mountWithHeaders();
    const band = columnBand(view);
    fireEvent.mouseDown(band.querySelector('[data-col="0"]')!);
    fireEvent.mouseDown(band.querySelector('[data-col="2"]')!, { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(VIEWPORT_ROWS * 3), MOUNTED);
    const applyOps = spyOn(view.workbook(), 'applyOps');

    // B lies inside the fully selected A:C run and drops past D's midpoint.
    fireEvent.pointerDown(band.querySelector('[data-col="1"]')!, {
      button: 0, clientX: columnPoint(1), clientY: 5, pointerId: 1 });
    fireEvent.pointerMove(band, { clientX: columnPoint(3) + 1, clientY: 5, pointerId: 1 });
    fireEvent.pointerUp(band, { clientX: columnPoint(3) + 1, clientY: 5, pointerId: 1 });

    expect(applyOps).not.toHaveBeenCalled();
  });

  it('resizes a whole selected column run as one batch of width ops', async () => {
    const view = await mountWithHeaders();
    const band = columnBand(view);
    fireEvent.mouseDown(band.querySelector('[data-col="1"]')!);
    fireEvent.mouseDown(band.querySelector('[data-col="3"]')!, { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view))
      .toHaveLength(VIEWPORT_ROWS * 3), MOUNTED);
    const applyOps = spyOn(view.workbook(), 'applyOps');

    // the D/E boundary is at E's leading edge; the drag widens D by 35px. The
    // band measures the track from the renderer's full size, not the offset
    // gap, so the expectation starts from the same number.
    const start = plain.grid.colOffsets[4]!;
    const size = plain.grid.colSizes?.[3] ?? start - plain.grid.colOffsets[3]!;
    fireEvent.pointerDown(band, { button: 0, clientX: start, clientY: 5, pointerId: 2 });
    fireEvent.pointerMove(band, { clientX: start + 35, clientY: 5, pointerId: 2 });
    fireEvent.pointerUp(band, { clientX: start + 35, clientY: 5, pointerId: 2 });

    // one edit carries every selected track, so undo takes the gesture back in
    // one step.
    expect(applyOps).toHaveBeenCalledTimes(1);
    const width = columnWidthFromPx(size + 35);
    expect(applyOps.mock.calls[0]![0]).toEqual([
      { type: 'setColWidth', sheet: 0, col: 1, width },
      { type: 'setColWidth', sheet: 0, col: 2, width },
      { type: 'setColWidth', sheet: 0, col: 3, width },
    ]);
  });

  it('resizes a lone column from its boundary with one op', async () => {
    const view = await mountWithHeaders();
    const band = columnBand(view);
    const applyOps = spyOn(view.workbook(), 'applyOps');

    // no whole-track selection: the B/C boundary widens B alone. As above,
    // the band starts from the renderer's full track size.
    const start = plain.grid.colOffsets[2]!;
    const size = plain.grid.colSizes?.[1] ?? start - plain.grid.colOffsets[1]!;
    fireEvent.pointerDown(band, { button: 0, clientX: start, clientY: 5, pointerId: 3 });
    fireEvent.pointerMove(band, { clientX: start + 35, clientY: 5, pointerId: 3 });
    fireEvent.pointerUp(band, { clientX: start + 35, clientY: 5, pointerId: 3 });

    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([
      { type: 'setColWidth', sheet: 0, col: 1, width: columnWidthFromPx(size + 35) },
    ]);
  });

  it('resizes a whole selected row run as one batch of height ops', async () => {
    const view = await mountWithHeaders();
    const band = view.surface.closest('[data-testid="xlsx-grid"]')!
      .querySelector('[data-testid="xlsx-row-headers"]')!;
    fireEvent.mouseDown(band.querySelector('[data-row="1"]')!);
    fireEvent.mouseDown(band.querySelector('[data-row="3"]')!, { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view))
      .toHaveLength(VIEWPORT_COLUMNS * 3), MOUNTED);
    const applyOps = spyOn(view.workbook(), 'applyOps');

    // the row 4/5 boundary sits at row 5's leading edge; the drag grows row 4
    // by 32px, in points.
    const start = plain.grid.rowOffsets[4]!;
    const size = start - plain.grid.rowOffsets[3]!;
    fireEvent.pointerDown(band, { button: 0, clientX: 20, clientY: start, pointerId: 4 });
    fireEvent.pointerMove(band, { clientX: 20, clientY: start + 32, pointerId: 4 });
    fireEvent.pointerUp(band, { clientX: 20, clientY: start + 32, pointerId: 4 });

    expect(applyOps).toHaveBeenCalledTimes(1);
    const height = rowHeightFromPx(size + 32);
    expect(applyOps.mock.calls[0]![0]).toEqual([
      { type: 'setRowHeight', sheet: 0, row: 1, height },
      { type: 'setRowHeight', sheet: 0, row: 2, height },
      { type: 'setRowHeight', sheet: 0, row: 3, height },
    ]);
  });

  it('extends from the anchor when a shift-pressed header is dragged', async () => {
    const view = await mountWithHeaders();
    const band = columnBand(view);
    fireEvent.mouseDown(band.querySelector('[data-col="0"]')!);
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(VIEWPORT_ROWS), MOUNTED);
    // shift-press D keeps the anchor at A while selecting A:D.
    fireEvent.mouseDown(band.querySelector('[data-col="3"]')!, { shiftKey: true });
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(VIEWPORT_ROWS * 4), MOUNTED);
    const applyOps = spyOn(view.workbook(), 'applyOps');

    // a modifier press always extends, so the drag keeps extending from A
    // instead of picking D up as a reorder.
    fireEvent.pointerDown(band.querySelector('[data-col="3"]')!, {
      button: 0, clientX: columnPoint(3), clientY: 5, pointerId: 1, shiftKey: true });
    fireEvent.pointerMove(band, { clientX: columnPoint(5), clientY: 5, pointerId: 1, shiftKey: true });
    fireEvent.pointerUp(band, { clientX: columnPoint(5), clientY: 5, pointerId: 1 });

    const addresses = selectedAddresses(view);
    expect(addresses).toHaveLength(VIEWPORT_ROWS * 6);
    expect(addresses.slice(0, 6)).toEqual(['A1', 'B1', 'C1', 'D1', 'E1', 'F1']);
    expect(addresses.slice(-1)[0]).toBe(`F${VIEWPORT_ROWS}`);
    expect(applyOps).not.toHaveBeenCalled();
  });

  // the keyboard listener lives on the scroller, so focus has to be there for a
  // key the user sends after a header press to reach the grid at all.
  it('takes focus from a column header press, so the next key moves the selection', async () => {
    const view = await mountWithHeaders();
    const band = columnBand(view);
    // a cell press is what normally focuses the scroller; blur puts focus back
    // on the body, the state a press on a toolbar or sheet control leaves.
    view.click({ row: 2, col: 2 });
    await waitFor(() => expect(document.activeElement).toBe(view.surface), MOUNTED);
    (view.surface as HTMLElement).blur();
    expect(document.activeElement).not.toBe(view.surface);

    // the fixture merges A1:D1, and a whole-column press anchors its focus on
    // row 0, so E is the first column whose top cell is outside that merge and
    // the next column right of it is a plain one-column move.
    fireEvent.mouseDown(band.querySelector('[data-col="4"]')!);
    await waitFor(() => expect(selectedAddresses(view)).toHaveLength(VIEWPORT_ROWS), MOUNTED);
    expect(document.activeElement).toBe(view.surface);
    // keys go to whatever holds focus, so this is the event a real key sends.
    fireEvent.keyDown(document.activeElement!, { key: 'ArrowRight' });
    await waitFor(() => expect(view.nameBox().value).toBe('F1'), MOUNTED);
  });

  for (const axis of ['col', 'row'] as const) {
    it(`still selects, focuses, opens the menu and resizes from a ${axis} header press with no chart`, async () => {
      const view = await mountWithHeaders();
      const band = view.surface.closest('[data-testid="xlsx-grid"]')!
        .querySelector(axis === 'col' ? '[data-testid="xlsx-column-headers"]' : '[data-testid="xlsx-row-headers"]')!;
      const label = band.querySelector(axis === 'col' ? '[data-col="4"]' : '[data-row="4"]')!;
      const offsets = axis === 'col' ? plain.grid.colOffsets : plain.grid.rowOffsets;
      const at = (offset: number) => axis === 'col' ? { clientX: offset, clientY: 5 } : { clientX: 20, clientY: offset };
      const applyOps = spyOn(view.workbook(), 'applyOps');
      view.click({ row: 2, col: 2 });
      await waitFor(() => expect(document.activeElement).toBe(view.surface), MOUNTED);
      (view.surface as HTMLElement).blur();

      const middle = at((offsets[4]! + offsets[5]!) / 2);
      fireEvent.pointerDown(label, { button: 0, pointerId: 1, ...middle });
      fireEvent.mouseDown(label, middle);
      fireEvent.pointerUp(band, { pointerId: 1, ...middle });
      await waitFor(() => expect(selectedAddresses(view))
        .toHaveLength(axis === 'col' ? VIEWPORT_ROWS : VIEWPORT_COLUMNS), MOUNTED);
      expect(document.activeElement).toBe(view.surface);

      fireEvent.pointerDown(label, { button: 2, pointerId: 2, ...middle });
      fireEvent.contextMenu(label, { button: 2, ...middle });
      await waitFor(() => view.view.getByTestId(axis === 'col' ? 'xlsx-column-header-menu' : 'xlsx-row-header-menu'));

      const start = offsets[2]!;
      const size = (axis === 'col' ? plain.grid.colSizes?.[1] : plain.grid.rowSizes?.[1]) ?? start - offsets[1]!;
      fireEvent.pointerDown(band, { button: 0, pointerId: 3, ...at(start) });
      fireEvent.pointerMove(band, { pointerId: 3, ...at(start + 32) });
      fireEvent.pointerUp(band, { pointerId: 3, ...at(start + 32) });
      expect(applyOps).toHaveBeenCalledTimes(1);
      expect(applyOps.mock.calls[0]![0]).toEqual([axis === 'col'
        ? { type: 'setColWidth', sheet: 0, col: 1, width: columnWidthFromPx(size + 32) }
        : { type: 'setRowHeight', sheet: 0, row: 1, height: rowHeightFromPx(size + 32) }]);
    });
  }

  it('shows the failure when the engine is gone before a header menu edit', async () => {
    const view = await mountWithHeaders();
    const label = view.surface.closest('[data-testid="xlsx-grid"]')!
      .querySelector('[data-testid="xlsx-row-headers"] [data-row="0"]')!;
    fireEvent.contextMenu(label, { button: 2, clientX: 20, clientY: 5 });
    const menu = await waitFor(() => view.view.getByTestId('xlsx-row-header-menu'));
    const version = spyOn(view.workbook(), 'version').mockImplementation(() => {
      throw new WebAssembly.RuntimeError('unreachable');
    });
    try {
      fireEvent.click(within(menu).getByRole('menuitem', { name: 'Delete rows' }));
      await waitFor(() => expect(view.view.getByText("Couldn't open this workbook")).toBeTruthy(), MOUNTED);
    } finally {
      version.mockRestore();
    }
  });

  it('declines a header menu edit that a table cannot follow', async () => {
    const book = openWorkbook(plain.bytes.slice());
    let bytes: Uint8Array;
    try {
      const catalog = book.readCells({ ranges: [] });
      if (!catalog.ok) throw new Error(catalog.failure.message);
      const target = { sheetId: catalog.sheets[0].sheetId, range: { kind: 'a1' as const, a1: 'Z1:Z3' } };
      expect(book.applyEdits({ expectVersion: book.version(), steps: [
        { op: 'setCellInputs', target, inputs: [['Amt'], ['1'], ['2']] },
        { op: 'addTable', target, name: 'Amounts' },
      ] })).toMatchObject({ ok: true });
      bytes = book.save();
    } finally { book.dispose(); }
    const view = await mountWithHeaders({ ...plain, bytes });
    const before = view.workbook().save();
    const label = view.surface.closest('[data-testid="xlsx-grid"]')!
      .querySelector('[data-testid="xlsx-row-headers"] [data-row="0"]')!;
    fireEvent.contextMenu(label, { button: 2, clientX: 20, clientY: 5 });
    const menu = await waitFor(() => view.view.getByTestId('xlsx-row-header-menu'));
    fireEvent.click(within(menu).getByRole('menuitem', { name: 'Delete rows' }));
    await waitFor(() => expect(view.view.getByTestId('xlsx-input-refusal').textContent)
      .toBe("This edit can't be applied: a table uses cells it would move. The workbook is unchanged."), MOUNTED);
    expect(view.view.queryByText("Couldn't open this workbook")).toBeNull();
    expect(view.workbook().save()).toEqual(before);
  });

  it('freezes the columns left of the header the menu opened on', async () => {
    const view = await mountWithHeaders();
    const band = view.surface.closest('[data-testid="xlsx-grid"]')!
      .querySelector('[data-testid="xlsx-column-headers"]')!;
    const applyOps = spyOn(view.workbook(), 'applyOps');
    fireEvent.contextMenu(band.querySelector('[data-col="1"]')!, { button: 2, clientX: 120, clientY: 5 });
    const menu = await waitFor(() => view.view.getByTestId('xlsx-column-header-menu'));
    fireEvent.click(within(menu).getByRole('menuitem', { name: 'Freeze column A' }));
    expect(applyOps).toHaveBeenCalledTimes(1);
    expect(applyOps.mock.calls[0]![0]).toEqual([
      { type: 'setFreezePane', sheet: 0, pane: { rows: 0, cols: 1, top_left: { row: 0, col: 1 } } },
    ]);
  });

  it('commits the open editor and moves the selection when another cell is clicked', async () => {
    const view = await mountEditor();

    view.doubleClick({ row: 2, col: 0 });
    expect(view.editor()?.value).toBe('Line item 1');

    view.type('Edited item');
    view.click({ row: 3, col: 1 });

    expect(view.editor()).toBeNull();
    expect(view.nameBox().value).toBe('B4');
    expect(view.workbook().cell(0, 2, 0).input).toBe('Edited item');
  });

  it('uses synchronous model bounds for Ctrl+End and reveals an empty used-range corner', async () => {
    const view = await mountEditor();
    const workbook = view.workbook();
    workbook.editCell(0, 9_999, 0, 'Far row');
    workbook.editCell(0, 0, 701, 'Far column');
    const before = workbook.save();
    const query = spyOn(workbook, 'selectionData');
    fireEvent.keyDown(view.surface, { key: 'End', ctrlKey: true });
    expect(query).toHaveBeenCalledWith(0, 0, 0, 'usedRange');
    query.mockRestore();
    expect(view.nameBox().value).toBe('ZZ10000');
    expect(view.formula()).toBe('');
    await waitFor(() => {
      expect(view.surface.scrollLeft).toBeGreaterThan(0);
      expect(view.surface.scrollTop).toBeGreaterThan(0);
    });
    fireEvent.keyDown(view.surface, { key: 'Home', ctrlKey: true });
    expect(view.nameBox().value).toBe('A1');
    expect(workbook.save()).toEqual(before);
  });

  it('preserves the selection when a synchronous used-range query fails', async () => {
    const view = await mountEditor();
    fireEvent.keyDown(view.surface, { key: 'ArrowRight' });
    fireEvent.keyDown(view.surface, { key: 'ArrowDown' });
    const before = view.nameBox().value;
    const workbook = view.workbook();
    const selectionData = workbook.selectionData.bind(workbook);
    const query = spyOn(workbook, 'selectionData').mockImplementation((...args) => {
      if (args[3] === 'usedRange') throw new Error('Query unavailable');
      return selectionData(...args);
    });
    fireEvent.keyDown(view.surface, { key: 'End', ctrlKey: true });
    expect(view.nameBox().value).toBe(before);
    query.mockRestore();
  });

  it('commits and reopens on the target when another cell is double-clicked', async () => {
    const view = await mountEditor();

    view.doubleClick({ row: 2, col: 0 });
    view.type('Edited item');
    view.doubleClick({ row: 3, col: 1 });

    expect(view.editor()?.value).toBe('200');
    expect(view.nameBox().value).toBe('B4');
    expect(view.workbook().cell(0, 2, 0).input).toBe('Edited item');
  });

  it('leaves a formula cell unchanged when the pointer moves on', async () => {
    const view = await mountEditor();

    view.doubleClick({ row: 2, col: 3 });
    expect(view.editor()?.value).toBe('=B3+C3');

    view.click({ row: 6, col: 0 });

    expect(view.editor()).toBeNull();
    expect(view.nameBox().value).toBe('A7');
    expect(view.workbook().cell(0, 2, 3).input).toBe('=B3+C3');

    view.doubleClick({ row: 3, col: 3 });
    expect(view.editor()?.value).toBe('=B4+C4');

    view.doubleClick({ row: 7, col: 0 });

    expect(view.editor()?.value).toBe('Line item 6');
    expect(view.nameBox().value).toBe('A8');
    expect(view.workbook().cell(0, 3, 3).input).toBe('=B4+C4');
  });

  it('keeps a press inside the open editor from committing or moving on', async () => {
    const view = await mountEditor();

    view.doubleClick({ row: 2, col: 0 });
    view.type('Edited item');
    view.pressInEditor({ row: 6, col: 0 });

    expect(view.editor()?.value).toBe('Edited item');
    expect(view.nameBox().value).toBe('A3');
    expect(view.workbook().cell(0, 2, 0).input).toBe('Line item 1');
  });

  it('keeps a double-click inside the open editor from reopening it', async () => {
    const view = await mountEditor();

    view.doubleClick({ row: 2, col: 0 });
    view.type('Edited item');
    view.doubleClickInEditor({ row: 2, col: 0 });

    expect(view.editor()?.value).toBe('Edited item');
  });

  it('dismisses the editor without following a hyperlink in the clicked cell', async () => {
    const view = await mountEditor(linked);

    view.doubleClick({ row: 2, col: 0 });
    view.type('Edited item');
    view.click(LINK_CELL);

    expect(view.editor()).toBeNull();
    expect(view.nameBox().value).toBe('E6');
    expect(opened).toEqual([]);

    view.click(LINK_CELL);

    expect(opened).toEqual([LINK_TARGET]);
  });
});

describe('XlsxEditor fill handle', () => {
  function dragHandle(
    view: { view: RenderResult },
    from: CellAddr,
    to: CellAddr
  ) {
    const handle = view.view.getByTestId('xlsx-fill-handle');
    fireEvent.pointerDown(handle, { button: 0, pointerId: 1, ...pointAt(plain, from) });
    fireEvent.pointerMove(handle, { pointerId: 1, ...pointAt(plain, to) });
    fireEvent.pointerUp(handle, { pointerId: 1, ...pointAt(plain, to) });
  }

  it('tiles the source down one column and commits one fillRange call', async () => {
    const view = await mountEditor();
    const workbook = view.workbook();
    view.click({ row: 2, col: 1 });
    expect(workbook.cell(0, 2, 1).input).toBe('100');
    const fill = spyOn(workbook, 'fillRange');

    dragHandle(view, { row: 2, col: 1 }, { row: 4, col: 1 });

    await waitFor(() => expect(fill).toHaveBeenCalledTimes(1));
    expect(fill).toHaveBeenCalledWith(0, 'B3', 'B3:B5');
    expect(workbook.cell(0, 3, 1).input).toBe('100');
    expect(workbook.cell(0, 4, 1).input).toBe('100');
    expect(view.view.queryByTestId('xlsx-fill-preview')).toBeNull();
  });

  it('tiles the source right one row and commits one fillRange call', async () => {
    const view = await mountEditor();
    const workbook = view.workbook();
    view.click({ row: 2, col: 1 });
    const fill = spyOn(workbook, 'fillRange');

    dragHandle(view, { row: 2, col: 1 }, { row: 2, col: 3 });

    await waitFor(() => expect(fill).toHaveBeenCalledTimes(1));
    expect(fill).toHaveBeenCalledWith(0, 'B3', 'B3:D3');
    expect(workbook.cell(0, 2, 2).input).toBe('100');
    expect(workbook.cell(0, 2, 3).input).toBe('100');
  });

  it('cancels the drag on Escape without calling the engine', async () => {
    const view = await mountEditor();
    const workbook = view.workbook();
    view.click({ row: 2, col: 1 });
    const before = workbook.save();
    const fill = spyOn(workbook, 'fillRange');
    const handle = view.view.getByTestId('xlsx-fill-handle');

    fireEvent.pointerDown(handle, { button: 0, pointerId: 1, ...pointAt(plain, { row: 2, col: 1 }) });
    fireEvent.pointerMove(handle, { pointerId: 1, ...pointAt(plain, { row: 4, col: 1 }) });
    expect(view.view.getByTestId('xlsx-fill-preview')).toBeDefined();
    fireEvent.keyDown(window, { key: 'Escape' });
    expect(view.view.queryByTestId('xlsx-fill-preview')).toBeNull();
    fireEvent.pointerUp(handle, { pointerId: 1, ...pointAt(plain, { row: 4, col: 1 }) });

    expect(fill).not.toHaveBeenCalled();
    expect(workbook.save()).toEqual(before);
    expect(view.nameBox().value).toBe('B3');
  });

  it('keeps the workbook and selection when the engine refuses the fill', async () => {
    const view = await mountEditor();
    const workbook = view.workbook();
    view.click({ row: 2, col: 1 });
    const before = workbook.save();
    const message = 'fill cannot safely preserve Excel tables';
    const fill = spyOn(workbook, 'fillRange').mockImplementation(() => {
      throw new Error(message);
    });

    dragHandle(view, { row: 2, col: 1 }, { row: 4, col: 1 });

    await waitFor(() => expect(view.view.getByTestId('xlsx-input-refusal').textContent).toBe(message));
    expect(fill).toHaveBeenCalledTimes(1);
    expect(workbook.save()).toEqual(before);
    expect(view.nameBox().value).toBe('B3');
  });

  it('shows the protected-sheet notice when sheet protection refuses the fill', async () => {
    const view = await mountEditor();
    const workbook = view.workbook();
    view.click({ row: 2, col: 1 });
    const before = workbook.save();
    const fill = spyOn(workbook, 'fillRange').mockImplementation(() => {
      throw new Error('B4 is locked on protected sheet "Sheet1"');
    });

    dragHandle(view, { row: 2, col: 1 }, { row: 4, col: 1 });

    await waitFor(() => expect(view.view.getByTestId('xlsx-input-refusal').textContent)
      .toBe('This cell is on a protected sheet.'));
    expect(fill).toHaveBeenCalledTimes(1);
    expect(view.error()).toBeNull();
    expect(workbook.save()).toEqual(before);

    const notice = view.view.getByTestId('xlsx-input-refusal');
    const save = spyOn(workbook, 'save');
    await act(async () => { fireEvent.keyDown(view.view.getByTestId('xlsx-scroll'), { key: 's', ctrlKey: true }); });
    expect(save).toHaveBeenCalledTimes(1);
    expect(notice.isConnected).toBe(true);
  });

  it('does not render the handle by default', async () => {
    const editor = await mountEditor(plain, undefined, false, false);
    editor.click({ row: 2, col: 1 });
    expect(editor.view.getByTestId('xlsx-selection')).toBeDefined();
    expect(editor.view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('renders the handle only for an editable selection', async () => {
    const editable = await mountEditor();
    editable.click({ row: 2, col: 1 });
    expect(editable.view.getByTestId('xlsx-fill-handle')).toBeDefined();
    await act(async () => { editable.view.unmount(); });

    const readOnly = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false} readOnly fillHandle
        file={plain.bytes.slice()} onReady={() => {}} />
    );
    await waitFor(() => expect(readOnly.getByTestId('xlsx-selection')).toBeDefined(), MOUNTED);
    expect(readOnly.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('anchors the handle on the true bottom-right of a partially off-screen selection and fills every row', async () => {
    const view = await mountEditor();
    const canvas = view.view.container.querySelector('canvas') as HTMLCanvasElement;
    canvas.getBoundingClientRect = () => new DOMRect(0, 0, 800, 600);
    const workbook = view.workbook();
    workbook.editCell(0, 99, 1, 'end');
    await act(async () => {
      view.api().selectCells(0, { anchor: { row: 0, col: 0 }, focus: { row: 99, col: 1 } });
    });
    await waitFor(() => expect(view.surface.scrollTop).toBeGreaterThan(0), MOUNTED);
    await act(async () => { fireEvent.scroll(view.surface); });
    // scrolled to B100, only the selection's last row is visible.
    await waitFor(() => expect(parseFloat((view.view.getByTestId('xlsx-selection') as HTMLElement).style.height)).toBeLessThan(100), MOUNTED);
    await waitFor(() => expect(parseFloat(fillHandleElement(view).style.top)).toBeLessThan(200), MOUNTED);
    const endpoint = view.api().getPositionAtPoint(790, 12);
    expect(endpoint).not.toBeNull();
    expect(endpoint!.col).toBeGreaterThan(1);
    const fill = spyOn(workbook, 'fillRange').mockImplementation(() => ({
      applied: true, sheetInfo: workbook.sheetInfo(),
    }));

    await act(async () => {
      fireEvent.pointerDown(fillHandleElement(view), { button: 0, pointerId: 1, clientX: 10, clientY: 12 });
      fireEvent.pointerMove(fillHandleElement(view), { pointerId: 1, clientX: 790, clientY: 12 });
    });
    expect(view.view.getByTestId('xlsx-fill-preview')).toBeDefined();
    await act(async () => {
      fireEvent.pointerUp(fillHandleElement(view), { pointerId: 1, clientX: 790, clientY: 12 });
    });

    await waitFor(() => expect(fill).toHaveBeenCalledTimes(1));
    const [sheet, source, destination] = fill.mock.calls[0];
    expect(sheet).toBe(0);
    expect(source).toMatch(/^A1:[A-Z]{1,3}100$/);
    expect(destination).toMatch(/^A1:[A-Z]{1,3}100$/);
    expect(destination).not.toBe(source);
  });

  it('clamps an off-screen bottom-right to the viewport and still fills the full row count', async () => {
    const view = await mountEditor();
    const canvas = view.view.container.querySelector('canvas') as HTMLCanvasElement;
    canvas.getBoundingClientRect = () => new DOMRect(0, 0, 800, 600);
    const workbook = view.workbook();
    workbook.editCell(0, 99, 1, 'end');
    await act(async () => {
      view.api().selectCells(0, { anchor: { row: 0, col: 0 }, focus: { row: 99, col: 1 } });
    });
    await waitFor(() => expect(view.surface.scrollTop).toBeGreaterThan(0), MOUNTED);
    await act(async () => {
      view.surface.scrollTop = 0;
      view.surface.scrollLeft = 0;
      fireEvent.scroll(view.surface);
    });
    // back at the top the selection's clipped edge spans the viewport, so the
    // handle is clamped there rather than pinned to B100's off-screen corner.
    await waitFor(() => expect(parseFloat((view.view.getByTestId('xlsx-selection') as HTMLElement).style.height)).toBeGreaterThan(500), MOUNTED);
    await waitFor(() => expect(parseFloat(fillHandleElement(view).style.top)).toBeGreaterThan(500), MOUNTED);
    const endpoint = view.api().getPositionAtPoint(790, 36);
    expect(endpoint).not.toBeNull();
    expect(endpoint!.col).toBeGreaterThan(1);
    const fill = spyOn(workbook, 'fillRange').mockImplementation(() => ({
      applied: true, sheetInfo: workbook.sheetInfo(),
    }));

    await act(async () => {
      fireEvent.pointerDown(fillHandleElement(view), { button: 0, pointerId: 1, clientX: 10, clientY: 596 });
      fireEvent.pointerMove(fillHandleElement(view), { pointerId: 1, clientX: 790, clientY: 36 });
    });
    expect(view.view.getByTestId('xlsx-fill-preview')).toBeDefined();
    await act(async () => {
      fireEvent.pointerUp(fillHandleElement(view), { pointerId: 1, clientX: 790, clientY: 36 });
    });

    await waitFor(() => expect(fill).toHaveBeenCalledTimes(1));
    const [sheet, source, destination] = fill.mock.calls[0];
    expect(sheet).toBe(0);
    expect(source).toMatch(/^A1:[A-Z]{1,3}100$/);
    expect(destination).toMatch(/^A1:[A-Z]{1,3}100$/);
    expect(destination).not.toBe(source);
  });

  function selectionSize(view: Awaited<ReturnType<typeof mountEditor>>) {
    return view.api().commands.getState('merge').value;
  }

  it('does not render the handle once Ctrl+A selects the whole sheet', async () => {
    const view = await mountEditor();
    view.click({ row: 2, col: 1 });
    expect(view.view.getByTestId('xlsx-fill-handle')).toBeDefined();

    for (let press = 0; press < 2 && selectionSize(view)?.rows !== 1_048_576; press++) {
      await act(async () => { fireEvent.keyDown(view.surface, { key: 'a', ctrlKey: true }); });
    }

    expect(selectionSize(view)).toEqual({ rows: 1_048_576, columns: 16_384 });
    expect(view.view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the handle once Ctrl+Shift+Down selects a whole empty column', async () => {
    const view = await mountEditor();
    view.click({ row: 0, col: 4 });
    expect(view.nameBox().value).toBe('E1');
    expect(view.view.getByTestId('xlsx-fill-handle')).toBeDefined();

    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'ArrowDown', ctrlKey: true, shiftKey: true });
    });
    await act(async () => { fireEvent.scroll(view.surface); });

    expect(selectionSize(view)).toEqual({ rows: 1_048_576, columns: 1 });
    expect(view.view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the handle once Ctrl+Shift+Right selects a whole empty row', async () => {
    const view = await mountEditor();
    await act(async () => { view.api().selectCells(0, selectionAt({ row: 63, col: 0 })); });
    await waitFor(() => expect(view.surface.scrollTop).toBeGreaterThan(0), MOUNTED);
    await act(async () => { fireEvent.scroll(view.surface); });
    expect(view.nameBox().value).toBe('A64');
    await waitFor(() => expect(view.view.getByTestId('xlsx-fill-handle')).toBeDefined(), MOUNTED);

    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'ArrowRight', ctrlKey: true, shiftKey: true });
    });
    await act(async () => { fireEvent.scroll(view.surface); });

    expect(selectionSize(view)).toEqual({ rows: 1, columns: 16_384 });
    expect(view.view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });
});

describe('fill handle with sheet headers', () => {
  it('renders no handle with headers and the fill handle both off', async () => {
    const view = await mountEditor(plain, undefined, false, false);
    view.click({ row: 2, col: 1 });
    await waitFor(() => expect(view.view.getByTestId('xlsx-selection')).toBeDefined());
    expect(view.view.queryByTestId('xlsx-grid')).toBeNull();
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
    expect(view.view.queryByTestId('xlsx-focus')).toBeNull();
    expect(view.view.queryByTestId('xlsx-active-cell')).toBeNull();
    expect(headerlessActiveCell(view.surface).style.border).toBe('2px solid #217346');
  });

  it('renders no handle with headers on and the fill handle off', async () => {
    const view = await mountEditor(plain, undefined, true, false);
    view.click({ row: 2, col: 1 });
    await waitFor(() => expect(view.view.getByTestId('xlsx-selection')).toBeDefined());
    expect(view.view.getByTestId('xlsx-grid')).toBeDefined();
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('anchors the handle on the range corner and fills B2:C3 down to B2:C6 with headers on', async () => {
    const view = await mountEditor(plain, undefined, true, true);
    const workbook = view.workbook();
    fireEvent.mouseDown(view.surface, pointAt(plain, { row: 1, col: 1 }));
    await act(async () => {
      fireEvent.mouseMove(view.surface, { ...pointAt(plain, { row: 2, col: 2 }), buttons: 1 });
    });
    await act(async () => {
      fireEvent.mouseUp(window, pointAt(plain, { row: 2, col: 2 }));
    });
    await waitFor(() => expect(view.nameBox().value).toBe('C3'));
    const corner = cellRect(plain.grid, 2, 2)!;
    const marquee = view.selectionBox()!;
    expect(marquee.style.left).toBe(`${Math.round(cellRect(plain.grid, 1, 1)!.x)}px`);
    expect(marquee.style.top).toBe(`${Math.round(cellRect(plain.grid, 1, 1)!.y)}px`);
    const handle = fillHandleElement(view);
    expect(parseFloat(handle.style.left)).toBeCloseTo(corner.x + corner.w - 4);
    expect(parseFloat(handle.style.top)).toBeCloseTo(corner.y + corner.h - 4);
    expect(Math.abs(parseFloat(handle.style.left) + 4
      - (parseFloat(marquee.style.left) + parseFloat(marquee.style.width)))).toBeLessThanOrEqual(0.5);
    expect(Math.abs(parseFloat(handle.style.top) + 4
      - (parseFloat(marquee.style.top) + parseFloat(marquee.style.height)))).toBeLessThanOrEqual(0.5);
    const fill = spyOn(workbook, 'fillRange').mockImplementation(() => ({
      applied: true, sheetInfo: workbook.sheetInfo(),
    }));

    fireEvent.pointerDown(handle, { button: 0, pointerId: 1, ...pointAt(plain, { row: 2, col: 2 }) });
    fireEvent.pointerMove(handle, { pointerId: 1, ...pointAt(plain, { row: 5, col: 2 }) });
    fireEvent.pointerUp(handle, { pointerId: 1, ...pointAt(plain, { row: 5, col: 2 }) });

    await waitFor(() => expect(fill).toHaveBeenCalledTimes(1));
    expect(fill).toHaveBeenCalledWith(0, 'B2:C3', 'B2:C6');
  });

  const headerSelectionSize = (view: Awaited<ReturnType<typeof mountEditor>>) =>
    view.api().commands.getState('merge').value;
  const headerGrid = (view: Awaited<ReturnType<typeof mountEditor>>) =>
    view.surface.closest('[data-testid="xlsx-grid"]')!;

  it('does not render the handle once a column header selects the whole column', async () => {
    const view = await mountEditor(plain, undefined, true, true);
    view.click({ row: 2, col: 1 });
    await waitFor(() => expect(view.view.getByTestId('xlsx-fill-handle')).toBeDefined(), MOUNTED);

    fireEvent.mouseDown(headerGrid(view).querySelector('[data-testid="xlsx-column-headers"] [data-col="0"]')!);

    await waitFor(() => expect(headerSelectionSize(view)).toEqual({ rows: 1_048_576, columns: 1 }), MOUNTED);
    expect(view.view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the handle once a row header selects the whole row', async () => {
    const view = await mountEditor(plain, undefined, true, true);
    view.click({ row: 2, col: 1 });
    await waitFor(() => expect(view.view.getByTestId('xlsx-fill-handle')).toBeDefined(), MOUNTED);

    fireEvent.mouseDown(headerGrid(view).querySelector('[data-testid="xlsx-row-headers"] [data-row="0"]')!);

    await waitFor(() => expect(headerSelectionSize(view)).toEqual({ rows: 1, columns: 16_384 }), MOUNTED);
    expect(view.view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });

  it('does not render the handle once the header corner selects the whole sheet', async () => {
    const view = await mountEditor(plain, undefined, true, true);
    view.click({ row: 2, col: 1 });
    await waitFor(() => expect(view.view.getByTestId('xlsx-fill-handle')).toBeDefined(), MOUNTED);

    fireEvent.click(headerGrid(view).querySelector('[data-testid="xlsx-grid-corner"]')!);

    await waitFor(() => expect(headerSelectionSize(view)).toEqual({ rows: 1_048_576, columns: 16_384 }), MOUNTED);
    expect(view.view.getByTestId('xlsx-selection')).toBeDefined();
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
  });
});

function fillHandleElement(view: { view: RenderResult }): HTMLElement {
  return view.view.getByTestId('xlsx-fill-handle');
}
describe('XlsxEditor chart objects', () => {
  it('selects a chart instead of the cells behind it, and deselects off it', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);

    fireEvent.mouseDown(view.surface, chartCenter(chart));
    const outline = await waitFor(() => view.outline()!);
    expect(outline.getAttribute('data-chart-id')).toBe(chart.id);
    // the press must not reach the cells under the chart at all: the grid
    // selection stays exactly where it was, not merely hidden.
    expect(view.nameBox().value).toBe('A1');
    expect(view.selectionBox()).toBeNull();
    fireEvent.mouseUp(window, chartCenter(chart));

    fireEvent.mouseDown(view.surface, { clientX: 2, clientY: 2 });
    await waitFor(() => expect(view.outline()).toBeNull());
    expect(view.selectionBox()).not.toBeNull();
    expect(view.nameBox().value).toBe('A1');
  });

  // the renderer paints a chart it cannot draw as a neutral box rather than
  // failing the frame. it is still an object on the sheet, so it must select
  // and move like any other.
  it('selects and moves a chart the renderer could not draw', async () => {
    const chart = undrawable.charts.find((candidate) => candidate.placeholder);
    expect(chart).toBeDefined();
    expect(chart!.movable).toBe(true);
    const view = await mountEditor(undrawable);
    await selectChart(view, chart!);

    expect(view.outline()!.getAttribute('data-chart-id')).toBe(chart!.id);
    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'ArrowRight', shiftKey: true });
    });
    await waitFor(() => expect(view.canUndo()).toBe(true), { timeout: 2000 });
    expect(view.error()).toBeNull();
    await waitFor(() => expect(view.outlineAt().x).toBe(Math.round(chart!.rect.x + 10)));
  });

  it('keeps cell-editing keys off the cells hidden behind a selected chart', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    const before = view.formula();

    fireEvent.mouseDown(view.surface, chartCenter(chart));
    await waitFor(() => view.outline()!);
    fireEvent.mouseUp(window, chartCenter(chart));

    for (const key of ['Delete', 'Backspace', 'x', 'Enter']) {
      await act(async () => {
        fireEvent.keyDown(view.surface, { key });
      });
    }

    expect(view.editor()).toBeNull();
    expect(view.outline()).not.toBeNull();
    expect(view.formula()).toBe(before);
    expect(view.canUndo()).toBe(false);
  });

  it('commits an open edit before taking the press, then selects the chart', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);

    view.doubleClick({ row: 1, col: 1 });
    view.type('Edited item');
    fireEvent.mouseDown(view.surface, chartCenter(chart));

    const outline = await waitFor(() => view.outline()!);
    expect(outline.getAttribute('data-chart-id')).toBe(chart.id);
    expect(view.editor()).toBeNull();
    expect(view.workbook().cell(0, 1, 1).input).toBe('Edited item');
    fireEvent.mouseUp(window, chartCenter(chart));
  });

  it('commits an edit whose input has scrolled out of the window', async () => {
    const SCROLLED_BY = 300;
    const probe = openWorkbook(charted.bytes.slice());
    let target: ChartRegion;
    try {
      target = (probe.displayList({ x: 0, y: SCROLLED_BY, ...VIEWPORT }).charts ?? [])[0];
    } finally {
      probe.dispose();
    }
    const view = await mountEditor(charted);

    view.doubleClick({ row: 1, col: 1 });
    view.type('Edited item');

    await act(async () => {
      view.surface.scrollTop = SCROLLED_BY;
      fireEvent.scroll(view.surface);
    });
    // the input unmounts once its cell leaves the painted window, so there is
    // no blur left to commit through: only the explicit commit saves the edit.
    expect(view.editor()).toBeNull();

    fireEvent.mouseDown(view.surface, chartCenter(target));
    await waitFor(() => view.outline()!);
    fireEvent.mouseUp(window, chartCenter(target));

    expect(view.workbook().cell(0, 1, 1).input).toBe('Edited item');
  });

  it('leaves a press inside the open editor to the editor, not a chart behind it', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);

    view.doubleClick({ row: 1, col: 1 });
    view.type('Edited item');
    // the press lands on the input, at coordinates the chart also covers: the
    // editor is a dom overlay, so without its guard the hit test would reach
    // the chart painted underneath.
    fireEvent.mouseDown(view.editor()!, chartCenter(chart));

    expect(view.editor()?.value).toBe('Edited item');
    expect(view.outline()).toBeNull();
  });

  it('drags a selected chart and repins it through the engine', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    const start = chartCenter(chart);

    fireEvent.mouseDown(view.surface, start);
    await waitFor(() => view.outline()!);
    fireEvent.mouseMove(view.surface, {
      clientX: start.clientX + 40,
      clientY: start.clientY + 24,
      buttons: 1,
    });
    expect(view.outline()!.style.left).toBe(`${chart.rect.x + 40}px`);

    await act(async () => {
      fireEvent.mouseUp(window, { clientX: start.clientX + 40, clientY: start.clientY + 24 });
    });

    await waitFor(() => {
      const at = view.outlineAt();
      expect(at.x).toBe(Math.round(chart.rect.x + 40));
      expect(at.y).toBe(Math.round(chart.rect.y + 24));
    });
  });

  it('draws eight resize handles and commits one south-east resize', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);

    const handles = view.handles();
    expect(handles.map((handle) => handle.dataset.handle)).toEqual(
      ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
    );
    expect(handles.every((handle) => handle.tagName === 'BUTTON')).toBe(true);
    expect(handles.every((handle) => !handle.hasAttribute('aria-hidden'))).toBe(true);
    expect(handles.every((handle) => handle.getAttribute('aria-label')?.startsWith('Resize chart'))).toBe(true);
    expect(view.handle('n')!.getAttribute('aria-keyshortcuts')).toBe('ArrowUp ArrowDown');
    expect(view.handle('e')!.getAttribute('aria-keyshortcuts')).toBe('ArrowLeft ArrowRight');
    expect(view.handle('ne')!.getAttribute('aria-keyshortcuts')).toBe('ArrowLeft ArrowRight ArrowUp ArrowDown');

    const se = view.handle('se')!;
    const resize = spyOn(view.workbook(), 'resizeChart');
    const undoDepth = view.workbook().historyState().undoDepth;
    const outline = view.outline()!;
    const width = parseFloat(outline.style.width);
    const height = parseFloat(outline.style.height);

    fireEvent.pointerDown(se, { button: 0, pointerId: 7, clientX: 200, clientY: 200 });
    fireEvent.pointerMove(window, { pointerId: 7, clientX: 220, clientY: 210 });
    // the live preview follows the pointer in content pixels.
    expect(parseFloat(outline.style.width)).toBeCloseTo(width + 20);
    expect(parseFloat(outline.style.height)).toBeCloseTo(height + 10);

    fireEvent.pointerUp(window, { pointerId: 7, button: 0, clientX: 220, clientY: 210 });
    expect(resize).toHaveBeenCalledTimes(1);
    expect(resize.mock.calls[0]).toEqual([0, chart.id, { left: 0, top: 0, right: 20, bottom: 10 }]);

    await waitFor(() => {
      const resized = (view.workbook().displayList({ x: 0, y: 0, ...VIEWPORT }).charts ?? [])
        .find((candidate) => candidate.id === chart.id);
      expect(resized!.rect.w).toBeCloseTo(chart.rect.w + 20, 1);
      expect(resized!.rect.h).toBeCloseTo(chart.rect.h + 10, 1);
    });
    // one gesture is one undo step.
    expect(view.workbook().historyState().undoDepth).toBe(undoDepth + 1);
  });

  it('shows the protected-sheet notice when sheet protection refuses a resize', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);
    const before = view.workbook().save();
    const resize = spyOn(view.workbook(), 'resizeChart').mockImplementation(() => {
      throw new Error('sheet "Data" is protected');
    });
    const se = view.handle('se')!;

    fireEvent.pointerDown(se, { button: 0, pointerId: 9, clientX: 200, clientY: 200 });
    fireEvent.pointerMove(window, { pointerId: 9, clientX: 220, clientY: 210 });
    fireEvent.pointerUp(window, { pointerId: 9, button: 0, clientX: 220, clientY: 210 });

    expect(resize).toHaveBeenCalledTimes(1);
    await waitFor(() => expect(view.view.queryByTestId('xlsx-input-refusal')?.textContent)
      .toBe('This cell is on a protected sheet.'));
    expect(view.error()).toBeNull();
    expect(view.workbook().save()).toEqual(before);
  });

  it('cancels a resize preview on escape without touching the workbook', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);
    const se = view.handle('se')!;
    const resize = spyOn(view.workbook(), 'resizeChart');
    const undoDepth = view.workbook().historyState().undoDepth;
    const outline = view.outline()!;
    const width = parseFloat(outline.style.width);

    fireEvent.pointerDown(se, { button: 0, pointerId: 8, clientX: 200, clientY: 200 });
    fireEvent.pointerMove(window, { pointerId: 8, clientX: 260, clientY: 240 });
    expect(parseFloat(outline.style.width)).toBeCloseTo(width + 60);

    fireEvent.keyDown(window, { key: 'Escape' });
    expect(parseFloat(outline.style.width)).toBeCloseTo(width);
    fireEvent.pointerUp(window, { pointerId: 8, button: 0, clientX: 260, clientY: 240 });

    expect(resize).not.toHaveBeenCalled();
    expect(view.workbook().historyState().undoDepth).toBe(undoDepth);
  });

  it('resizes from a focused handle with the arrow keys', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);
    const se = view.handle('se')!;
    const resize = spyOn(view.workbook(), 'resizeChart');
    const undoDepth = view.workbook().historyState().undoDepth;

    se.focus();
    fireEvent.keyDown(se, { key: 'ArrowRight', shiftKey: true });
    expect(resize).toHaveBeenCalledTimes(1);
    expect(resize.mock.calls[0]).toEqual([0, chart.id, { left: 0, top: 0, right: 10, bottom: 0 }]);
    await waitFor(() => expect(view.workbook().historyState().undoDepth).toBe(undoDepth + 1));
  });

  it('consumes out-of-axis arrows on a handle instead of nudging the chart', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);
    const move = spyOn(view.workbook(), 'moveChart');
    const resize = spyOn(view.workbook(), 'resizeChart');
    const undoDepth = view.workbook().historyState().undoDepth;

    // ArrowRight on the north handle has no resize axis, but it must still be
    // swallowed: bubbling it would start the selected chart's nudge timer.
    fireEvent.keyDown(view.handle('n')!, { key: 'ArrowRight' });
    await settle();

    expect(move).not.toHaveBeenCalled();
    expect(resize).not.toHaveBeenCalled();
    expect(view.workbook().historyState().undoDepth).toBe(undoDepth);
    expect(view.outlineAt().x).toBe(Math.round(chart.rect.x));
  });

  it('draws no handles before a chart is selected', async () => {
    const view = await mountEditor(charted);
    expect(view.handles()).toHaveLength(0);
  });

  it('withholds handles from a chart whose anchor cannot resize', async () => {
    // a one-cell/absolute anchor paints a region but the engine refuses resize.
    const oneCell = charted.charts.find((chart) => !chart.resizable)!;
    const view = await mountEditor(charted);
    await selectChart(view, oneCell);
    expect(view.handles()).toHaveLength(0);
  });

  it('withholds handles from a placeholder chart', async () => {
    const placeholder = undrawable.charts.find((chart) => chart.placeholder)!;
    const view = await mountEditor(undrawable);
    await selectChart(view, placeholder);
    expect(view.handles()).toHaveLength(0);
  });

  it('withholds handles from a pinned chart', async () => {
    const pinned = charted.charts.find((chart) => !chart.movable)!;
    const view = await mountEditor(charted);
    await selectChart(view, pinned);
    expect(view.handles()).toHaveLength(0);
  });

  it('withholds handles when the editor is read-only', async () => {
    // read-only hides the formula bar, so readiness is the painted selection,
    // not the name box the editable harness waits on.
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={charted.bytes.slice()} readOnly />
    );
    await waitFor(() => expect(view.queryByTestId('xlsx-selection')).not.toBeNull(), MOUNTED);
    const surface = view.getByTestId('xlsx-scroll');
    const chart = charted.charts[0];
    fireEvent.mouseDown(surface, chartCenter(chart));
    await waitFor(() => expect(view.queryByTestId('xlsx-chart-selection')).not.toBeNull());
    fireEvent.mouseUp(window, chartCenter(chart));
    expect(view.queryAllByTestId('xlsx-chart-resize-handle')).toHaveLength(0);
  });

  it('lands a run of arrow nudges as one undoable edit', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);

    // key repeat: five presses preview locally and touch nothing.
    act(() => {
      for (let press = 0; press < 5; press++) {
        fireEvent.keyDown(view.surface, { key: 'ArrowRight' });
      }
    });
    expect(view.outlineAt().x).toBe(Math.round(chart.rect.x + 5));
    expect(view.canUndo()).toBe(false);

    await waitFor(() => expect(view.canUndo()).toBe(true), { timeout: 2000 });
    expect(view.outlineAt().x).toBe(Math.round(chart.rect.x + 5));

    // one burst is one undo step, not five.
    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'z', ctrlKey: true });
    });
    await waitFor(() => expect(view.outlineAt().x).toBe(Math.round(chart.rect.x)));
    expect(view.canUndo()).toBe(false);
  });

  it('drops a pending burst when the file is swapped under it', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);

    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'ArrowRight', shiftKey: true });
    });
    expect(view.canUndo()).toBe(false);

    // the editor stays mounted across a file swap, so a burst still in flight
    // would fire against the workbook that replaced the one it was typed on.
    await view.reopenWith(charted);
    await waitFor(() => expect(view.nameBox().value).toBe('A1'));
    await settle();

    expect(view.error()).toBeNull();
    expect(view.canUndo()).toBe(false);
    const still = (view.workbook().displayList({ x: 0, y: 0, ...VIEWPORT }).charts ?? []).find(
      (candidate) => candidate.id === chart.id
    );
    expect(Math.round(still!.rect.x)).toBe(chartRounded(chart).x);
  });

  it('discards a burst that returns to where it started', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);

    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'ArrowRight', shiftKey: true });
      fireEvent.keyDown(view.surface, { key: 'ArrowLeft', shiftKey: true });
    });
    expect(view.outlineAt().x).toBe(Math.round(chart.rect.x));

    await settle();
    expect(view.canUndo()).toBe(false);
    expect(view.outlineAt().x).toBe(Math.round(chart.rect.x));
  });

  it('keeps the workbook in view after a failed save and says that the changes are still there', async () => {
    let fails = true;
    const view = await mountEditor(charted, () => { if (fails) throw new Error('raw text'); });
    const save = () => act(async () => { fireEvent.keyDown(view.surface, { key: 's', ctrlKey: true }); });

    await save();
    const shown = (id: string) => document.querySelector(`[data-testid="${id}"]`)?.textContent;
    expect(shown('xlsx-input-refusal')).toBe('The workbook could not be saved. Your changes are still here.');
    expect(shown('xlsx-error')).toBeUndefined();
    expect(document.body.textContent).not.toContain('raw text');

    fails = false;
    await save();
    expect(shown('xlsx-input-refusal')).toBeUndefined();
  });

  it('lands a pending burst before a save reads the workbook', async () => {
    const [chart] = charted.charts;
    const saved: Uint8Array[] = [];
    const view = await mountEditor(charted, (bytes) => saved.push(bytes));
    await selectChart(view, chart);

    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'ArrowRight', shiftKey: true });
    });
    expect(view.canUndo()).toBe(false);

    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 's', ctrlKey: true });
    });

    expect(view.canUndo()).toBe(true);
    expect(saved).toHaveLength(1);
    const reopened = openWorkbook(saved[0]);
    try {
      const moved = (reopened.displayList({ x: 0, y: 0, ...VIEWPORT }).charts ?? []).find(
        (candidate) => candidate.id === chart.id
      );
      expect(Math.round(moved!.rect.x)).toBe(Math.round(chart.rect.x + 10));
    } finally {
      reopened.dispose();
    }
  });

  it('drops a selection and its pending burst on escape', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    await selectChart(view, chart);

    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'ArrowRight', shiftKey: true });
    });
    fireEvent.keyDown(view.surface, { key: 'Escape' });

    await waitFor(() => expect(view.outline()).toBeNull());
    await settle();
    expect(view.canUndo()).toBe(false);
  });

  it('cancels an armed drag on escape instead of landing it on release', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    const start = chartCenter(chart);

    fireEvent.mouseDown(view.surface, start);
    await waitFor(() => view.outline()!);
    fireEvent.mouseMove(view.surface, {
      clientX: start.clientX + 40,
      clientY: start.clientY + 24,
      buttons: 1,
    });
    fireEvent.keyDown(view.surface, { key: 'Escape' });
    await waitFor(() => expect(view.outline()).toBeNull());

    await act(async () => {
      fireEvent.mouseUp(window, { clientX: start.clientX + 40, clientY: start.clientY + 24 });
    });

    expect(view.canUndo()).toBe(false);
  });

  it('never arms a drag from a non-primary press', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    const start = chartCenter(chart);

    fireEvent.mouseDown(view.surface, { ...start, button: 2 });
    const outline = await waitFor(() => view.outline()!);
    expect(outline.getAttribute('data-chart-id')).toBe(chart.id);
    // the context menu swallows the matching release, so the next unrelated
    // primary release anywhere must not land a move.
    await act(async () => {
      fireEvent.mouseUp(window, { clientX: start.clientX + 200, clientY: start.clientY + 150 });
    });

    expect(view.canUndo()).toBe(false);
    expect(view.outlineAt()).toEqual(chartRounded(chart));
  });

  it('disarms a drag whose release was lost when the next press arrives', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    const start = chartCenter(chart);

    fireEvent.mouseDown(view.surface, start);
    await waitFor(() => view.outline()!);
    // no mouseup: the release went somewhere this window never saw.
    fireEvent.mouseDown(view.surface, { clientX: 2, clientY: 2 });
    await act(async () => {
      fireEvent.mouseUp(window, { clientX: start.clientX + 300, clientY: start.clientY + 300 });
    });

    expect(view.canUndo()).toBe(false);
  });

  it('hit-tests the frame it painted, not a scroll offset it has not drawn yet', async () => {
    const SCROLLED_BY = 400;
    const target = charted.charts[0];
    const point = chartCenter(target);
    const probe = openWorkbook(charted.bytes.slice());
    try {
      // the fixture must genuinely disagree at this point across the two
      // viewports, or this proves nothing.
      const stale = probe.chartAtPoint(
        { x: 0, y: SCROLLED_BY, ...VIEWPORT },
        point.clientX,
        point.clientY
      );
      expect(stale?.id).not.toBe(target.id);
    } finally {
      probe.dispose();
    }

    const view = await mountEditor(charted);
    // freeze the repaint: scrolling now advances the scroll offset while the
    // canvas still shows the frame painted at the old one.
    const scheduled = window.requestAnimationFrame;
    window.requestAnimationFrame = (() => 0) as typeof window.requestAnimationFrame;
    try {
      view.surface.scrollTop = SCROLLED_BY;
      fireEvent.scroll(view.surface);
      fireEvent.mouseDown(view.surface, point);
      const outline = await waitFor(() => view.outline()!);
      expect(outline.getAttribute('data-chart-id')).toBe(target.id);
      fireEvent.mouseUp(window, point);
    } finally {
      window.requestAnimationFrame = scheduled;
    }
  });

  it('selects a chart pinned to the sheet but never drags it', async () => {
    const pinned = charted.charts.find((chart) => !chart.movable);
    expect(pinned).toBeDefined();
    const view = await mountEditor(charted);
    const start = chartCenter(pinned!);

    fireEvent.mouseDown(view.surface, start);
    const outline = await waitFor(() => view.outline()!);
    expect(outline.getAttribute('data-chart-id')).toBe(pinned!.id);

    await act(async () => {
      fireEvent.mouseMove(view.surface, {
        clientX: start.clientX + 40,
        clientY: start.clientY + 24,
        buttons: 1,
      });
      fireEvent.mouseUp(window, { clientX: start.clientX + 40, clientY: start.clientY + 24 });
    });

    expect(view.outlineAt().x).toBe(chartRounded(pinned!).x);

    await act(async () => {
      fireEvent.keyDown(view.surface, { key: 'ArrowRight', shiftKey: true });
    });
    await settle();
    expect(view.nameBox().value).toBe('A1');
    expect(view.outlineAt().x).toBe(chartRounded(pinned!).x);
    // the engine refuses to repin an absolute anchor, so a nudge that reached
    // it would surface as an error overlay rather than doing nothing.
    expect(view.error()).toBeNull();
    expect(view.canUndo()).toBe(false);

    fireEvent.mouseMove(view.surface, start);
    expect(view.surface.style.cursor).toBe('pointer');
  });

  it('abandons a drag whose release the window never saw', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);
    const start = chartCenter(chart);

    fireEvent.mouseDown(view.surface, start);
    await waitFor(() => view.outline()!);
    // the button comes back up off-window: the next move reports none held.
    fireEvent.mouseMove(view.surface, {
      clientX: start.clientX + 60,
      clientY: start.clientY + 60,
      buttons: 0,
    });

    await act(async () => {
      fireEvent.mouseUp(window, { clientX: start.clientX + 500, clientY: start.clientY + 500 });
    });

    expect(view.outlineAt().x).toBe(chartRounded(chart).x);
    expect(view.canUndo()).toBe(false);
  });

  it('drops a selection that scrolls out of the painted frame', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted);

    fireEvent.mouseDown(view.surface, chartCenter(chart));
    await waitFor(() => view.outline()!);
    fireEvent.mouseUp(window, chartCenter(chart));

    await act(async () => {
      view.surface.scrollTop = 4000;
      fireEvent.scroll(view.surface);
    });

    // no invisible selection left swallowing the keyboard.
    await waitFor(() => expect(view.outline()).toBeNull());
    await waitFor(() => expect(view.selectionBox()).not.toBeNull());
  });
});

describe('XlsxEditor replace dialog', () => {
  it('opens with Mod+H and applies a previewed replacement', async () => {
    const view = await mountEditor();
    fireEvent.keyDown(view.surface, { key: 'h', ...(isMacPlatform() ? { metaKey: true } : { ctrlKey: true }) });
    const dialog = await waitFor(() => view.view.getByRole('dialog'));
    fireEvent.change(within(dialog).getByRole('textbox', { name: 'Find' }), {
      target: { value: 'Quarterly' },
    });
    fireEvent.change(within(dialog).getByRole('textbox', { name: 'Replace with' }), {
      target: { value: 'Yearly' },
    });
    fireEvent.click(within(dialog).getByRole('button', { name: 'Preview' }));
    await waitFor(() => expect(within(dialog).getByRole('status').textContent).toContain('Matched'));

    fireEvent.click(within(dialog).getByRole('button', { name: 'Replace all' }));
    await waitFor(() => expect(view.workbook().cell(0, 0, 0).input).toBe('Yearly Budget Report'));
  });
});

describe('XlsxEditor chart objects with sheet headers', () => {
  const headerGrid = (view: Awaited<ReturnType<typeof mountEditor>>) =>
    view.surface.closest('[data-testid="xlsx-grid"]')!;
  const presses: [string, (view: Awaited<ReturnType<typeof mountEditor>>) => void][] = [
    ['a column header', (view) => {
      fireEvent.mouseDown(headerGrid(view).querySelector('[data-testid="xlsx-column-headers"] [data-col="0"]')!);
    }],
    ['the select-all corner', (view) => {
      fireEvent.click(headerGrid(view).querySelector('[data-testid="xlsx-grid-corner"]')!);
    }],
  ];

  for (const [target, press] of presses) {
    it(`drops the chart selection and its resize gesture when ${target} is pressed`, async () => {
      const [chart] = charted.charts;
      const view = await mountEditor(charted, undefined, true);
      await selectChart(view, chart);
      expect(view.handles()).toHaveLength(8);
      const resize = spyOn(view.workbook(), 'resizeChart');
      const undoDepth = view.workbook().historyState().undoDepth;
      const width = parseFloat(view.outline()!.style.width);

      fireEvent.pointerDown(view.handle('se')!, { button: 0, pointerId: 11, clientX: 200, clientY: 200 });
      fireEvent.pointerMove(window, { pointerId: 11, clientX: 220, clientY: 210 });
      expect(parseFloat(view.outline()!.style.width)).toBeCloseTo(width + 20);

      press(view);
      await waitFor(() => expect(view.outline()).toBeNull());
      expect(view.handles()).toHaveLength(0);

      // selecting the chart again must not revive the abandoned gesture.
      await selectChart(view, chart);
      expect(parseFloat(view.outline()!.style.width)).toBeCloseTo(width);
      fireEvent.pointerMove(window, { pointerId: 11, clientX: 260, clientY: 240 });
      expect(parseFloat(view.outline()!.style.width)).toBeCloseTo(width);
      fireEvent.pointerUp(window, { pointerId: 11, button: 0, clientX: 260, clientY: 240 });

      expect(resize).not.toHaveBeenCalled();
      expect(view.workbook().historyState().undoDepth).toBe(undoDepth);
      expect(view.handles()).toHaveLength(8);
    });

    it(`drops the chart selection and disarms its move when ${target} is pressed`, async () => {
      const [chart] = charted.charts;
      const view = await mountEditor(charted, undefined, true);
      const start = chartCenter(chart);
      const move = spyOn(view.workbook(), 'moveChart');

      fireEvent.mouseDown(view.surface, start);
      await waitFor(() => view.outline()!);
      fireEvent.mouseMove(view.surface, { clientX: start.clientX + 40, clientY: start.clientY + 24, buttons: 1 });
      expect(view.outline()!.style.left).toBe(`${chart.rect.x + 40}px`);

      press(view);
      await waitFor(() => expect(view.outline()).toBeNull());
      expect(view.handles()).toHaveLength(0);

      await act(async () => {
        fireEvent.mouseUp(window, { clientX: start.clientX + 40, clientY: start.clientY + 24 });
      });
      await settle();

      expect(move).not.toHaveBeenCalled();
      expect(view.canUndo()).toBe(false);
    });
  }

  it('drops the chart selection at pointer down on the corner over a whole-sheet selection', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted, undefined, true);
    const corner = headerGrid(view).querySelector('[data-testid="xlsx-grid-corner"]')!;
    fireEvent.click(corner);
    await selectChart(view, chart);
    expect(view.handles()).toHaveLength(8);

    fireEvent.pointerDown(corner, { button: 0, pointerId: 12 });
    expect(view.outline()).toBeNull();
    fireEvent.click(corner);
    expect(view.outline()).toBeNull();
    expect(view.handles()).toHaveLength(0);
  });

  it('ends a chart resize at pointer down on the corner, before any release', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted, undefined, true);
    await selectChart(view, chart);
    const resize = spyOn(view.workbook(), 'resizeChart');
    const undoDepth = view.workbook().historyState().undoDepth;
    const width = parseFloat(view.outline()!.style.width);
    fireEvent.pointerDown(view.handle('se')!, { button: 0, pointerId: 11, clientX: 200, clientY: 200 });
    fireEvent.pointerMove(window, { pointerId: 11, clientX: 220, clientY: 210 });
    expect(parseFloat(view.outline()!.style.width)).toBeCloseTo(width + 20);

    fireEvent.pointerDown(headerGrid(view).querySelector('[data-testid="xlsx-grid-corner"]')!,
      { button: 0, pointerId: 12 });
    expect(view.outline()).toBeNull();
    expect(view.handles()).toHaveLength(0);
    fireEvent.pointerUp(window, { pointerId: 11, button: 0, clientX: 220, clientY: 210 });

    expect(resize).not.toHaveBeenCalled();
    expect(view.workbook().historyState().undoDepth).toBe(undoDepth);
  });

  it('drops the chart selection at pointer down on a column resize edge and still resizes the column', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted, undefined, true);
    await selectChart(view, chart);
    const applyOps = spyOn(view.workbook(), 'applyOps');
    const band = headerGrid(view).querySelector('[data-testid="xlsx-column-headers"]')!;
    const start = charted.grid.colOffsets[2]!;
    const size = charted.grid.colSizes?.[1] ?? start - charted.grid.colOffsets[1]!;

    fireEvent.pointerDown(band, { button: 0, clientX: start, clientY: 5, pointerId: 3 });
    expect(view.outline()).toBeNull();
    expect(view.handles()).toHaveLength(0);
    fireEvent.pointerMove(band, { clientX: start + 35, clientY: 5, pointerId: 3 });
    fireEvent.pointerUp(band, { clientX: start + 35, clientY: 5, pointerId: 3 });

    await waitFor(() => expect(applyOps).toHaveBeenCalledTimes(1));
    expect(applyOps.mock.calls[0]![0]).toEqual([
      { type: 'setColWidth', sheet: 0, col: 1, width: columnWidthFromPx(size + 35) },
    ]);
  });

  for (const axis of ['col', 'row'] as const) {
    const band = (view: Awaited<ReturnType<typeof mountEditor>>) => headerGrid(view)
      .querySelector(axis === 'col' ? '[data-testid="xlsx-column-headers"]' : '[data-testid="xlsx-row-headers"]')!;
    const at = (offset: number) => axis === 'col' ? { clientX: offset, clientY: 5 } : { clientX: 20, clientY: offset };

    it(`ends a chart move at pointer down on a ${axis} label, before any release`, async () => {
      const [chart] = charted.charts;
      const view = await mountEditor(charted, undefined, true);
      const start = chartCenter(chart);
      const move = spyOn(view.workbook(), 'moveChart');
      fireEvent.mouseDown(view.surface, start);
      await waitFor(() => view.outline()!);
      fireEvent.mouseMove(view.surface, { clientX: start.clientX + 40, clientY: start.clientY + 24, buttons: 1 });
      expect(view.outline()!.style.left).toBe(`${chart.rect.x + 40}px`);

      const offsets = axis === 'col' ? charted.grid.colOffsets : charted.grid.rowOffsets;
      const middle = at((offsets[0]! + offsets[1]!) / 2);
      fireEvent.pointerDown(band(view).querySelector(axis === 'col' ? '[data-col="0"]' : '[data-row="0"]')!,
        { button: 0, pointerId: 5, ...middle });
      expect(view.outline()).toBeNull();
      expect(view.handles()).toHaveLength(0);
      fireEvent.pointerUp(band(view), { pointerId: 5, ...middle });
      await act(async () => {
        fireEvent.mouseUp(window, { clientX: start.clientX + 40, clientY: start.clientY + 24 });
      });
      await settle();

      expect(move).not.toHaveBeenCalled();
      expect(view.canUndo()).toBe(false);
    });

    it(`ends a chart resize at pointer down on a ${axis} resize edge and still resizes the ${axis}`, async () => {
      const [chart] = charted.charts;
      const view = await mountEditor(charted, undefined, true);
      await selectChart(view, chart);
      const resize = spyOn(view.workbook(), 'resizeChart');
      const applyOps = spyOn(view.workbook(), 'applyOps');
      const width = parseFloat(view.outline()!.style.width);
      fireEvent.pointerDown(view.handle('se')!, { button: 0, pointerId: 11, clientX: 200, clientY: 200 });
      fireEvent.pointerMove(window, { pointerId: 11, clientX: 220, clientY: 210 });
      expect(parseFloat(view.outline()!.style.width)).toBeCloseTo(width + 20);

      const offsets = axis === 'col' ? charted.grid.colOffsets : charted.grid.rowOffsets;
      const start = offsets[1]!;
      const size = (axis === 'col' ? charted.grid.colSizes?.[0] : charted.grid.rowSizes?.[0]) ?? start - offsets[0]!;
      fireEvent.pointerDown(band(view), { button: 0, pointerId: 3, ...at(start) });
      expect(view.outline()).toBeNull();
      expect(view.handles()).toHaveLength(0);
      fireEvent.pointerMove(band(view), { pointerId: 3, ...at(start + 35) });
      fireEvent.pointerUp(band(view), { pointerId: 3, ...at(start + 35) });
      fireEvent.pointerUp(window, { pointerId: 11, button: 0, clientX: 220, clientY: 210 });

      await waitFor(() => expect(applyOps).toHaveBeenCalledTimes(1));
      expect(applyOps.mock.calls[0]![0]).toEqual([axis === 'col'
        ? { type: 'setColWidth', sheet: 0, col: 0, width: columnWidthFromPx(size + 35) }
        : { type: 'setRowHeight', sheet: 0, row: 0, height: rowHeightFromPx(size + 35) }]);
      expect(resize).not.toHaveBeenCalled();
    });
  }

  it('hides the cell marquee and fill handle under a selected chart and keeps the cell selection', async () => {
    const [chart] = charted.charts;
    const view = await mountEditor(charted, undefined, true);
    const selected = () =>
      Array.from(view.view.queryAllByRole('gridcell', { selected: true }) as Element[],
        (cell) => (cell.textContent ?? '').split(',')[0]!.trim()).sort();
    const key = (key: string, shiftKey = false) =>
      act(async () => { fireEvent.keyDown(view.surface, { key, shiftKey }); });
    // charts.xlsx hides column C and row 3, so the arrows step from B2 to D4.
    view.click({ row: 1, col: 1 });
    await key('ArrowDown');
    await key('ArrowRight');
    await key('ArrowRight', true);
    await key('ArrowRight', true);
    await key('ArrowDown', true);
    await waitFor(() => expect(selected()).toEqual(['D4', 'D5', 'E4', 'E5', 'F4', 'F5']), MOUNTED);
    expect(view.selectionBox()).not.toBeNull();
    expect(view.view.queryByTestId('xlsx-fill-handle')).not.toBeNull();

    await selectChart(view, chart);

    expect(view.selectionBox()).toBeNull();
    expect(view.view.queryAllByTestId('xlsx-selection-fill')).toEqual([]);
    expect(view.view.queryByTestId('xlsx-fill-handle')).toBeNull();
    expect(view.view.queryByTestId('xlsx-active-cell')).toBeNull();

    fireEvent.keyDown(view.surface, { key: 'Escape' });
    await waitFor(() => expect(view.outline()).toBeNull());
    await waitFor(() => expect(view.selectionBox()).not.toBeNull());
    expect(selected()).toEqual(['D4', 'D5', 'E4', 'E5', 'F4', 'F5']);
  });
});

type GatedItem = { types: string[]; getType(type: string): Promise<Blob> };
const gatedClipboard = () => {
  let release!: () => void;
  const gate = new Promise<void>((resolve) => { release = resolve; });
  const state = { items: [] as GatedItem[] };
  let first = true;
  const originalClipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  const originalItem = Object.getOwnPropertyDescriptor(globalThis, 'ClipboardItem');
  Object.defineProperty(globalThis, 'ClipboardItem', {
    configurable: true,
    value: class {
      constructor(private readonly data: Record<string, Blob | Promise<Blob>>) {}
      get types() { return Object.keys(this.data); }
      async getType(type: string) { return this.data[type]!; }
    },
  });
  Object.defineProperty(navigator, 'clipboard', {
    configurable: true,
    value: {
      readText: async () => {
        const items = state.items;
        if (first) { first = false; await gate; }
        return items[0] ? (await items[0].getType('text/plain')).text() : '';
      },
      read: async () => state.items,
      write: async (next: GatedItem[]) => { state.items = next; },
      writeText: async (text: string) => {
        state.items = [{ types: ['text/plain'], getType: async () => new Blob([text], { type: 'text/plain' }) }];
      },
    },
  });
  return {
    state,
    release: () => release(),
    restore: () => {
      if (originalClipboard) Object.defineProperty(navigator, 'clipboard', originalClipboard);
      else Reflect.deleteProperty(navigator, 'clipboard');
      if (originalItem) Object.defineProperty(globalThis, 'ClipboardItem', originalItem);
      else Reflect.deleteProperty(globalThis, 'ClipboardItem');
    },
  };
};

describe('XlsxEditor host integration', () => {
  it('keeps viewing mode navigable without exposing user mutations', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    let changes = 0;
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={plain.bytes.slice()}
        onChange={() => changes++}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
        readOnly
      />
    );
    await mounted.ready();
    const surface = view.getByTestId('xlsx-scroll');
    const target = { row: 2, col: 0 };
    const before = api!.handle.cell(0, target.row, target.col).input;

    fireEvent.doubleClick(surface, pointAt(plain, target));
    fireEvent.keyDown(surface, { key: 'x' });
    fireEvent.keyDown(surface, { key: 'Delete' });

    expect(view.queryByTestId('xlsx-toolbar')).toBeNull();
    expect(view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(api!.handle.cell(0, target.row, target.col).input).toBe(before);
    expect(changes).toBe(0);

    await act(async () => {
      expect(api!.selectCells(0, selectionAt({ row: 3, col: 1 }))).toBe(true);
    });
    await waitFor(() => {
      const selected = view.getByRole('gridcell', { selected: true });
      expect(selected.textContent).toContain('B4');
    });
    await act(async () => api!.clearSelection());
    await waitFor(() =>
      expect(view.queryAllByRole('gridcell', { selected: true })).toHaveLength(0)
    );
    expect(api!.selectCells(99, selectionAt({ row: 0, col: 0 }))).toBe(false);
  });

  it('notifies on applied edits and saves through the host API', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    let changes = 0;
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={plain.bytes.slice()}
        onChange={() => changes++}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
      />
    );
    await mounted.ready();
    const surface = view.getByTestId('xlsx-scroll');
    const target = { row: 2, col: 0 };

    await act(async () => {
      expect(api!.selectCells(0, selectionAt(target))).toBe(true);
    });
    fireEvent.doubleClick(surface, pointAt(plain, target));
    const editor = await waitFor(() => view.getByTestId('xlsx-cell-editor'));
    fireEvent.change(editor, { target: { value: 'Host edit' } });
    fireEvent.keyDown(editor, { key: 'Enter' });
    expect(changes).toBe(1);

    await act(async () => {
      api!.selectCells(0, selectionAt({ row: 3, col: 1 }));
      api!.clearSelection();
    });
    let saved!: Uint8Array;
    await act(async () => {
      saved = api!.save();
    });
    expect(changes).toBe(1);

    const reopened = openWorkbook(saved);
    try {
      expect(reopened.cell(0, target.row, target.col).input).toBe('Host edit');
    } finally {
      reopened.dispose();
    }
  });

  for (const escape of [true, false]) it(`${escape ? 'escape cancels' : 'without escape, runs'} a cut queued behind a pending paste`, async () => {
    const file = plain.bytes.slice();
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const clipboard = gatedClipboard();
    const { state } = clipboard;

    try {
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={file}
        onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
      await mounted.ready();
      const surface = view.getByTestId('xlsx-scroll');
      const source = { row: 40, col: 10 };
      const destination = { row: 40, col: 12 };
      const value = 'Moved value';
      await act(async () => { api!.handle.editCells(0, [{ ...source, input: value }]); });
      expect(api!.handle.cell(0, source.row, source.col).input).toBe(value);
      expect(api!.handle.cell(0, destination.row, destination.col).input).toBe('');

      await act(async () => { api!.selectCells(0, selectionAt(destination)); });
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await act(async () => { api!.selectCells(0, selectionAt(source)); });
      fireEvent.keyDown(surface, { key: 'x', ctrlKey: true });
      if (escape) fireEvent.keyDown(surface, { key: 'Escape' });
      await act(async () => clipboard.release());
      if (escape) {
        await act(async () => {});
        expect(state.items).toHaveLength(1);
        expect(api!.handle.cell(0, source.row, source.col).input).toBe(value);
        return;
      }
      await waitFor(() => expect(api!.handle.cell(0, source.row, source.col).input).toBe(''));
      expect(state.items).toHaveLength(1);
      await act(async () => { api!.selectCells(0, selectionAt(destination)); });
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await waitFor(() => expect(api!.handle.cell(0, destination.row, destination.col).input).toBe(value));
    } finally {
      clipboard.restore();
    }
  });

  it('keeps a cut made behind a pending paste on the clipboard after an earlier copy', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const clipboard = gatedClipboard();
    try {
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
        onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
      await mounted.ready();
      const surface = view.getByTestId('xlsx-scroll');
      const copied = { row: 40, col: 10 };
      const cut = { row: 40, col: 11 };
      const destination = { row: 40, col: 12 };
      await act(async () => {
        api!.handle.editCells(0, [{ ...copied, input: 'Copied value' }, { ...cut, input: 'Cut value' }]);
      });

      await act(async () => { api!.selectCells(0, selectionAt(destination)); });
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await act(async () => { api!.selectCells(0, selectionAt(copied)); });
      fireEvent.keyDown(surface, { key: 'c', ctrlKey: true });
      await act(async () => { api!.selectCells(0, selectionAt(cut)); });
      fireEvent.keyDown(surface, { key: 'x', ctrlKey: true });
      await act(async () => clipboard.release());

      await waitFor(() => expect(api!.handle.cell(0, cut.row, cut.col).input).toBe(''));
      expect(await (await clipboard.state.items[0]!.getType('text/plain')).text()).toBe('Cut value');
      await act(async () => { api!.selectCells(0, selectionAt(destination)); });
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await waitFor(() => expect(api!.handle.cell(0, destination.row, destination.col).input).toBe('Cut value'));
      expect(api!.handle.cell(0, copied.row, copied.col).input).toBe('Copied value');
    } finally {
      clipboard.restore();
    }
  });

  describe('in-thread clipboard value types', () => {
    const text = (value: string): xlsx.XlsxCellValue => ({ kind: 'text', value });
    const number = (value: number): xlsx.XlsxCellValue => ({ kind: 'number', value });
    const overflow = '-' + '9'.repeat(309);
    const rows: [string, string, xlsx.XlsxCellValue][] = [
      ['', '<v>5</v>', number(5)],
      ['', '<v>-5</v>', number(-5)],
      ['t="inlineStr"', '<is><t>-5</t></is>', text('-5')],
      ['t="inlineStr"', '<is><t>=1+1</t></is>', text('=1+1')],
      ['t="inlineStr"', '<is><t>+x</t></is>', text('+x')],
      ['t="inlineStr"', '<is><t>-abc</t></is>', text('-abc')],
      ['', '<f>1+1</f><v>2</v>', number(2)],
      ['s="2"', '<v>45000</v>', number(45000)],
      ['s="3"', '<v>-0.05</v>', number(-0.05)],
      ['t="b"', '<v>1</v>', { kind: 'bool', value: true }],
      ['t="e"', '<v>#DIV/0!</v>', { kind: 'error', value: '#DIV/0!' }],
      ['', '', { kind: 'empty' }],
      ['s="1"', '', text('-5')],
      ['s="1" t="s"', '<v>0</v>', text('-5')],
      ['s="1" t="inlineStr"', '<is><t>-5</t></is>', text('-5')],
      ['t="str"', '<f>"-"&amp;5</f><v>-5</v>', text('-5')],
      ['s="1"', '<v>-5</v>', number(-5)],
      ['', '<v>-1.5E-7</v>', number(-1.5e-7)],
      ['', '<v>-1.2345678901234567E+25</v>', number(-1.2345678901234567e25)],
      ['', '<v>-0.12345678901234568</v>', number(-0.12345678901234568)],
      ['t="inlineStr"', `<is><t>${overflow}</t></is>`, text(overflow)],
    ];

    async function clipboardBook() {
      const zip = await JSZip.loadAsync(await hostProposalWorkbook());
      const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
      const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
      const parts = ['styles', 'sharedStrings'];
      const types = await zip.file('[Content_Types].xml')!.async('string');
      zip.file('[Content_Types].xml', types.replace('</Types>', parts.map((name) =>
        `<Override PartName="/xl/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${name}+xml"/>`
      ).join('') + '</Types>'));
      const links = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
      zip.file('xl/_rels/workbook.xml.rels', links.replace('</Relationships>', parts.map((name) =>
        `<Relationship Id="${name}" Type="${rels}/${name}" Target="${name}.xml"/>`
      ).join('') + '</Relationships>'));
      zip.file('xl/sharedStrings.xml', `<sst xmlns="${ns}" count="1" uniqueCount="1"><si><t>-5</t></si></sst>`);
      zip.file('xl/styles.xml', `<styleSheet xmlns="${ns}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills>
        <borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="4">
        ${[0, 49, 14, 9].map((id) => `<xf numFmtId="${id}" applyNumberFormat="1"/>`).join('')}</cellXfs></styleSheet>`);
      for (const sheet of [1, 2]) {
        const data = rows.map(([attrs, content], i) => {
          const n = i + 1;
          const source = sheet === 1 ? `<c r="A${n}" ${attrs}>${content}</c>` : '';
          return `<row r="${n}">${source}<c r="B${n}"><v>99</v></c><c r="C${n}"><v>98</v></c>
            <c r="D${n}" s="1" t="inlineStr"><is><t>before</t></is></c></row>`;
        }).join('');
        zip.file(`xl/worksheets/sheet${sheet}.xml`, `<worksheet xmlns="${ns}"><sheetData>${data}</sheetData></worksheet>`);
      }
      return fixtureFrom(await zip.generateAsync({ type: 'uint8array' }));
    }

    for (const [cut, target] of [
      [false, 'same sheet'], [false, 'tiled'], [false, 'other sheet'], [false, 'Text format'],
      [true, 'same sheet'], [true, 'Text format'],
    ] as const) {
      const action = cut ? 'unmarked cut keeps negative numbers as text'
        : target === 'Text format' ? 'marked copy replaces Text format' : 'marked copy preserves value types';
      it(`${action} and undo restores the target (${target})`, async () => {
        const { api, workbook, surface } = await mountEditor(await clipboardBook());
        const clipboard = gatedClipboard();
        const book = workbook();
        const column = (sheet: number, letter: string) => {
          const result = book.readCells({ ranges: [{ sheetId: `sheet:${sheet}`,
            range: { kind: 'a1', a1: `${letter}1:${letter}${rows.length}` } }] });
          if (!result.ok) throw new Error(result.failure.message);
          return result.ranges[0].cells.map(([cell]) => cell.value);
        };
        try {
          clipboard.release();
          const last = rows.length - 1;
          await act(async () => {
            book.editCells(0, [{ row: 12, col: 0, input: '-5' }]);
            api().selectCells(0, { anchor: { row: 0, col: 0 }, focus: { row: last, col: 0 } });
          });
          const source = column(0, 'A');
          expect(source).toEqual(rows.map(([, , value]) => value));
          const inputs = book.rangeCells(0, `A1:A${rows.length}`).map(([cell]) => cell.input);
          await act(async () => { fireEvent.keyDown(surface, { key: cut ? 'x' : 'c', ctrlKey: true }); });
          expect(clipboard.state.items[0].types.includes('text/html')).toBe(!cut);
          if (cut) expect(book.cell(0, 0, 0).input).toBe('');
          const sheet = target === 'other sheet' ? 1 : 0;
          const col = target === 'Text format' ? 3 : 1;
          const columns = target === 'tiled' ? ['B', 'C'] : [col === 3 ? 'D' : 'B'];
          const read = () => columns.map((letter) => column(sheet, letter));
          const before = read();
          await act(async () => {
            api().selectCells(sheet, { anchor: { row: 0, col }, focus: { row: last, col: col + columns.length - 1 } });
          });
          await act(async () => { fireEvent.keyDown(surface, { key: 'v', ctrlKey: true }); });
          const expected = !cut ? source : source.map((value, i) => {
            if (value.kind === 'empty') return value;
            if (target === 'Text format' || (value.kind === 'number' && value.value < 0)) {
              return text(inputs[i].replace(/^'/, ''));
            }
            return value;
          });
          expect(read()).toEqual(columns.map(() => expected));
          await act(async () => { expect(await api().commands.execute('undo', null)).toMatchObject({ ok: true }); });
          expect(read()).toEqual(before);
        } finally {
          clipboard.restore();
        }
      });
    }
  });

  it('rebases a two-row copy when the async clipboard returns LF', async () => {
    const { api, workbook, surface } = await mountEditor();
    const clipboard = gatedClipboard();
    try {
      const anchor = { row: 40, col: 10 };
      const focus = { row: 41, col: 10 };
      await act(async () => {
        workbook().editCells(0, [{ ...anchor, input: '3' }, { ...focus, input: '=K41*2' }]);
        api().selectCells(0, { anchor, focus });
      });
      await act(async () => { fireEvent.keyDown(surface, { key: 'c', ctrlKey: true }); });
      clipboard.release();
      const text = await navigator.clipboard.readText();
      expect(text).toBe('3\r\n=K41*2');
      navigator.clipboard.readText = async () => text.replace(/\r\n/g, '\n');
      await act(async () => { api().selectCells(0, selectionAt({ row: 44, col: 14 })); });
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await waitFor(() => expect(workbook().cell(0, 45, 14).input).toBe('=O45*2'));
    } finally {
      clipboard.restore();
    }
  });

  it('rebases a pending paste from the copy it read after a newer copy', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const clipboard = gatedClipboard();
    try {
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
        onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
      await mounted.ready();
      const surface = view.getByTestId('xlsx-scroll');
      await act(async () => {
        api!.handle.editCells(0, [{ row: 40, col: 10, input: '=K40' }, { row: 40, col: 14, input: 'Newer' }]);
      });

      await act(async () => { api!.selectCells(0, selectionAt({ row: 40, col: 10 })); });
      await act(async () => { fireEvent.keyDown(surface, { key: 'c', ctrlKey: true }); });
      await act(async () => { api!.selectCells(0, selectionAt({ row: 41, col: 10 })); });
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await act(async () => { api!.selectCells(0, selectionAt({ row: 40, col: 14 })); });
      await act(async () => { fireEvent.keyDown(surface, { key: 'c', ctrlKey: true }); });
      await act(async () => clipboard.release());

      await waitFor(() => expect(api!.handle.cell(0, 41, 10).input).toBe('=K41'));
    } finally {
      clipboard.restore();
    }
  });

  it('does not finish an asynchronous paste after entering viewing mode', async () => {
    const file = plain.bytes.slice();
    let api: XlsxEditorApi | undefined;
    let resolveClipboard!: (text: string) => void;
    const clipboardText = new Promise<string>((resolve) => {
      resolveClipboard = resolve;
    });
    const originalClipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { readText: () => clipboardText },
    });

    try {
      const mounted = readySignal<XlsxEditorApi>();
      const onReady = (ready: XlsxEditorApi) => {
        api = ready;
        mounted.onReady(ready);
      };
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={file} onReady={onReady} />);
      await mounted.ready();
      const target = { row: 2, col: 0 };
      const before = api!.handle.cell(0, target.row, target.col).input;
      await act(async () => {
        api!.selectCells(0, selectionAt(target));
      });

      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={file} onReady={onReady} readOnly />);
      await act(async () => resolveClipboard('late paste'));

      expect(api!.handle.cell(0, target.row, target.col).input).toBe(before);
    } finally {
      if (originalClipboard) {
        Object.defineProperty(navigator, 'clipboard', originalClipboard);
      } else {
        Reflect.deleteProperty(navigator, 'clipboard');
      }
    }
  });

  it('applies an accepted paste and sends no move for a header drag made while it reads', async () => {
    // the fixture merges A1:D1, which refuses a column move across it.
    const prepared = openWorkbook(plain.bytes.slice());
    let file: Uint8Array;
    try {
      prepared.applyOps([{
        type: 'unmergeCells', sheet: 0,
        range: { start: { row: 0, col: 0 }, end: { row: 0, col: 3 } },
      }]);
      prepared.editCells(0, [
        { row: 0, col: 0, input: '10' },
        { row: 0, col: 1, input: '20' },
        { row: 0, col: 2, input: '' },
        { row: 0, col: 3, input: '40' },
        { row: 0, col: 4, input: '50' },
      ]);
      file = prepared.save();
    } finally {
      prepared.dispose();
    }

    let resolveClipboard!: (text: string) => void;
    const clipboardText = new Promise<string>((resolve) => {
      resolveClipboard = resolve;
    });
    const originalClipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { readText: () => clipboardText },
    });
    try {
      const view = await mountWithHeaders({ bytes: file, grid: plain.grid, charts: plain.charts });
      const handle = view.workbook();
      const row = () => [0, 1, 2, 3, 4].map((col) => handle.cell(0, 0, col).input);
      const applyOps = spyOn(handle, 'applyOps');
      expect(row()).toEqual(['10', '20', '', '40', '50']);
      view.click({ row: 0, col: 1 });

      // the paste is accepted and its clipboard read is held open...
      fireEvent.keyDown(view.surface, { key: 'v', ctrlKey: true });

      // ...then B is selected by its header and dragged past D.
      const band = view.surface.closest('[data-testid="xlsx-grid"]')!
        .querySelector('[data-testid="xlsx-column-headers"]')!;
      const start = (plain.grid.colOffsets[1]! + plain.grid.colOffsets[2]!) / 2;
      const drop = plain.grid.colOffsets[4]! - 1;
      fireEvent.mouseDown(band.querySelector('[data-col="1"]')!);
      fireEvent.pointerDown(band.querySelector('[data-col="1"]')!, {
        button: 0, clientX: start, clientY: 5, pointerId: 1 });
      fireEvent.pointerMove(band, { clientX: drop, clientY: 5, pointerId: 1 });
      fireEvent.pointerUp(band, { clientX: drop, clientY: 5, pointerId: 1 });

      expect(applyOps).not.toHaveBeenCalled();
      expect(row()).toEqual(['10', '20', '', '40', '50']);

      await act(async () => resolveClipboard('99'));

      await waitFor(() => expect(row()).toEqual(['10', '99', '', '40', '50']));
      expect(applyOps).not.toHaveBeenCalled();
    } finally {
      if (originalClipboard) Object.defineProperty(navigator, 'clipboard', originalClipboard);
      else Reflect.deleteProperty(navigator, 'clipboard');
    }
  });
});

describe('XlsxEditor proposal review', () => {
  it('reviews a staged proposal through accept, undo, reject, stale warning, and force apply', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()} onReady={(ready) => { api = ready; mounted.onReady(ready); }} />
    );
    await mounted.ready();
    const workbook = api!.handle;
    const before = workbook.cell(0, 6, 4).input;
    const stage = async (input: string) => {
      await act(async () => {
        workbook.propose('Audit agent', 'Review this change', [
          { sheet: 0, row: 6, col: 4, input },
        ]);
        api!.refreshProposals();
      });
    };

    await stage('12');
    expect(workbook.cell(0, 6, 4).input).toBe(before);
    fireEvent.click(view.getByTestId('xlsx-proposals-button'));
    expect(view.getByTestId('xlsx-proposal').textContent).toContain('Audit agent');
    fireEvent.click(view.getByTestId('xlsx-proposal-accept'));
    await waitFor(() => expect(workbook.cell(0, 6, 4).input).toBe('12'));
    expect(workbook.listProposals()).toHaveLength(0);
    fireEvent.click(view.getByTestId('xlsx-undo'));
    await waitFor(() => expect(workbook.cell(0, 6, 4).input).toBe(before));

    await stage('24');
    fireEvent.click(view.getByTestId('xlsx-proposal-reject'));
    await waitFor(() => expect(workbook.listProposals()).toHaveLength(0));
    expect(workbook.cell(0, 6, 4).input).toBe(before);

    await stage('42');
    await act(async () => {
      workbook.editCell(0, 6, 4, '99');
      api!.refreshProposals();
    });
    fireEvent.click(view.getByTestId('xlsx-proposal-accept'));
    await waitFor(() =>
      expect(view.getByTestId('xlsx-proposal-stale').textContent).toContain('E7')
    );
    expect(workbook.cell(0, 6, 4).input).toBe('99');
    fireEvent.click(view.getByTestId('xlsx-proposal-force'));
    await waitFor(() => expect(workbook.cell(0, 6, 4).input).toBe('42'));
    expect(workbook.listProposals()).toHaveLength(0);

    await act(async () => {
      workbook.editCell(0, 1, 6, '10');
    });
    await stage('=G2*2');
    expect(view.getByTestId('xlsx-proposal-cell-new').textContent).toBe('20');
    await act(async () => {
      workbook.editCell(0, 1, 6, '99');
      api!.refreshProposals();
    });
    fireEvent.click(view.getByTestId('xlsx-proposal-accept'));
    await waitFor(() =>
      expect(view.getByTestId('xlsx-proposal-cell-new').textContent).toBe('198')
    );
    expect(workbook.cell(0, 6, 4).input).toBe('42');
    fireEvent.click(view.getByTestId('xlsx-proposal-accept'));
    await waitFor(() => expect(workbook.cell(0, 6, 4).input).toBe('=G2*2'));
    expect(workbook.listProposals()).toHaveLength(0);
  });
});

describe('XlsxEditor pending host edits', () => {
  it('settles a pending chart move before selecting another sheet', async () => {
    const source = openWorkbook(charted.bytes);
    source.applyOps([{ type: 'addSheet', index: 1, name: 'Extra' }]);
    const file = source.save();
    source.dispose();
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={file}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
      />
    );
    await mounted.ready();
    const surface = view.getByTestId('xlsx-scroll');
    const chart = api!.handle.displayList({ x: 0, y: 0, ...VIEWPORT }).charts![0];
    await waitFor(() => {
      fireEvent.mouseDown(surface, chartCenter(chart));
      fireEvent.mouseUp(window, chartCenter(chart));
      expect(view.queryByTestId('xlsx-chart-selection')).not.toBeNull();
    }, MOUNTED);
    await act(async () => {
      fireEvent.keyDown(surface, { key: 'ArrowRight' });
    });
    expect(
      Math.round(parseFloat(view.getByTestId('xlsx-chart-selection').style.left))
    ).toBe(Math.round(chart.rect.x + 1));
    await act(async () => {
      expect(api!.selectCells(1, selectionAt({ row: 0, col: 0 }))).toBe(true);
    });
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 350));
    });
    await act(async () => {
      api!.selectCells(0, selectionAt({ row: 0, col: 0 }));
    });
    const after = api!.handle
      .displayList({ x: 0, y: 0, ...VIEWPORT })
      .charts!.find((c) => c.id === chart.id)!;
    expect(after.rect.x).toBe(chart.rect.x + 1);
  });

  it('commits the current cell draft before selecting another cell', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={plain.bytes.slice()}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
      />
    );
    await mounted.ready();
    const target = { row: 2, col: 0 };
    await act(async () => {
      api!.selectCells(0, selectionAt(target));
    });
    fireEvent.doubleClick(view.getByTestId('xlsx-scroll'), pointAt(plain, target));
    const editor = await waitFor(() => view.getByTestId('xlsx-cell-editor'));
    fireEvent.change(editor, { target: { value: 'Draft that must survive' } });
    await act(async () => {
      api!.selectCells(0, selectionAt({ row: 3, col: 1 }));
    });
    expect(api!.handle.cell(0, target.row, target.col).input).toBe(
      'Draft that must survive'
    );
  });
  for (const source of ['cell', 'formula'] as const) {
    for (const action of ['save', 'clear', 'select'] as const) {
      it(`commits a ${source} draft before host ${action}`, async () => {
        let api: XlsxEditorApi | undefined;
        const mounted = readySignal<XlsxEditorApi>();
        let changes = 0;
        const view = render(
          <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
            file={plain.bytes.slice()}
            onChange={() => {
              changes += 1;
            }}
            onReady={(ready) => {
              api = ready;
              mounted.onReady(ready);
            }}
          />
        );
        await mounted.ready();
        const target = { row: 2, col: 0 };
        await act(async () => {
          api!.selectCells(0, selectionAt(target));
        });
        if (source === 'cell') {
          fireEvent.doubleClick(view.getByTestId('xlsx-scroll'), pointAt(plain, target));
        }
        const input = view.getByTestId(
          source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input'
        );
        fireEvent.change(input, { target: { value: 'Saved draft' } });
        expect(api!.selectCells(-1, selectionAt(target))).toBe(false);
        expect(api!.handle.cell(0, target.row, target.col).input).toBe('Line item 1');
        let saved: Uint8Array | undefined;
        await act(async () => {
          if (action === 'save') saved = api!.save();
          else if (action === 'clear') api!.clearSelection();
          else api!.selectCells(0, selectionAt({ row: 3, col: 1 }));
        });
        expect(api!.handle.cell(0, target.row, target.col).input).toBe('Saved draft');
        expect(changes).toBe(1);
        if (saved) {
          const reopened = openWorkbook(saved);
          try {
            expect(reopened.cell(0, target.row, target.col).input).toBe('Saved draft');
          } finally {
            reopened.dispose();
          }
        }
      });
    }
  }
  it('commits the next cell edit on blur after a host save', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={plain.bytes.slice()}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
      />
    );
    await mounted.ready();
    const target = { row: 2, col: 0 };
    await act(async () => {
      api!.selectCells(0, selectionAt(target));
    });
    fireEvent.change(view.getByTestId('xlsx-formula-input'), {
      target: { value: 'First draft' },
    });
    await act(async () => {
      api!.save();
    });
    fireEvent.doubleClick(view.getByTestId('xlsx-scroll'), pointAt(plain, target));
    const editor = view.getByTestId('xlsx-cell-editor');
    fireEvent.change(editor, { target: { value: 'Second draft' } });
    fireEvent.blur(editor);
    expect(api!.handle.cell(0, target.row, target.col).input).toBe('Second draft');
  });
});

describe('async XLSX structure commands', () => {
  const sheets = [
    { name: 'Review' }, { name: 'Hidden', visibility: 'veryHidden' },
    { name: 'Other' }, { name: 'Trailing', visibility: 'hidden' },
  ] as const;
  const initial = { names: sheets.map((sheet) => sheet.name), active: 'Review', cells: ['Review!B3=100', 'Review!A100=1'] };
  const twoMountTimeout = 20_000;

  async function mountStructure(
    file: Uint8Array, worker = false, plugins?: XlsxAsyncEditorProps['plugins'], onChange?: () => void,
  ) {
    const session = worker ? await createTestWorkbookSession(file, undefined, { includeEditState: true }) : null;
    const open = session && spyOn(editableWorkbookSessionBackend, 'open').mockResolvedValue(session);
    let api: XlsxAsyncEditorApi | undefined;
    const mounted = readySignal<XlsxAsyncEditorApi>();
    const onReady = (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); };
    try {
      const element = (readOnly = false) => worker
        ? <XlsxWorkerEditor backend="peerless" file={file} onReady={onReady} plugins={plugins} readOnly={readOnly} />
        : <XlsxEditor experimentalWorkerOpen={false} file={file} onReady={onReady} onChange={onChange} plugins={plugins} readOnly={readOnly} />;
      const view = render(element());
      await mounted.ready();
      return {
        view: within(view.container),
        api: api!,
        commands: api!.commands,
        setReadOnly: (readOnly: boolean) => view.rerender(element(readOnly)),
        async execute<K extends XlsxCommandId>(id: K, args: XlsxCommandArgs[K]) {
          let result!: XlsxCommandResult;
          await act(async () => { result = await api!.commands.execute(id, args); });
          return result;
        },
        async active(name: string) {
          await waitFor(() => {
            expect(view.container.querySelector('[role="tab"][aria-selected="true"]')?.textContent).toBe(name);
            if (session) {
              const { activeSheet, sheets } = session.editState;
              expect(sheets?.find((sheet) => sheet.index === activeSheet)?.name).toBe(name);
            }
          }, MOUNTED);
        },
        async snapshot() {
          const catalog = await api!.readCells({ ranges: [] });
          if (!catalog.ok) throw new Error(catalog.failure.message);
          const data = await api!.readCells({ ranges: catalog.sheets.map(({ sheetId }) => ({
            sheetId, range: { kind: 'a1', a1: 'A1:C101' },
          })) });
          if (!data.ok) throw new Error(data.failure.message);
          return {
            names: catalog.sheets.map((sheet) => sheet.name),
            active: view.container.querySelector('[role="tab"][aria-selected="true"]')?.textContent,
            cells: data.ranges.flatMap(({ target, cells }) => cells.flat()
              .filter((cell) => cell.value.kind !== 'empty')
              .map((cell) => `${catalog.sheets.find((sheet) => sheet.sheetId === target.sheetId)?.name}!${cell.a1}=${cell.displayText}`)),
          };
        },
      };
    } finally { open?.mockRestore(); }
  }

  it.each([
    ['insertRows', { position: 'below' }, { cells: ['Review!B4=100', 'Review!A101=1'] }],
    ['insertColumns', { position: 'right' }, { cells: ['Review!C3=100', 'Review!A100=1'] }],
    ['deleteRows', null, { cells: ['Review!B2=100', 'Review!A99=1'] }],
    ['deleteColumns', null, { cells: ['Review!A3=100'] }],
    ['insertSheet', null, { names: ['Sheet5', ...initial.names], active: 'Sheet5' }],
    ['deleteSheet', null, { names: ['Hidden', 'Other', 'Trailing'], active: 'Other', cells: [] }],
    ['renameSheet', { name: 'Renamed' }, { names: ['Renamed', 'Hidden', 'Other', 'Trailing'], active: 'Renamed', cells: ['Renamed!B3=100', 'Renamed!A100=1'] }],
    ['moveSheet', { direction: 'right' }, { names: ['Hidden', 'Other', 'Review', 'Trailing'] }],
  ] as const)('executes and undoes %s on both routes', async (id, args, change) => {
    const file = await hostProposalWorkbook(sheets);
    const inThread = await mountStructure(file);
    const worker = await mountStructure(file, true);
    const expected = { ...initial, ...change, names: [...('names' in change ? change.names : initial.names)],
      cells: [...('cells' in change ? change.cells : initial.cells)] };
    for (const editor of [worker, inThread]) {
      expect(await editor.snapshot()).toEqual(initial);
      expect(await editor.execute(id, args)).toEqual({ ok: true, status: 'executed' });
      await editor.active(expected.active);
      expect(await editor.snapshot()).toEqual(expected);
      expect(await editor.execute('undo', null)).toEqual({ ok: true, status: 'executed' });
      await editor.active(initial.active);
      expect(await editor.snapshot()).toEqual(initial);
      expect(await editor.execute('undo', null)).toMatchObject({ ok: false, failure: { code: 'nothing-to-undo' } });
    }
  }, twoMountTimeout);

  it.each([
    ['deleteSheet', null, 'last-sheet', [sheets[0], sheets[1]], 'Review'],
    ['moveSheet', { direction: 'left' }, 'sheet-at-edge', sheets, 'Review'],
    ['moveSheet', { direction: 'right' }, 'sheet-at-edge', sheets, 'Other'],
    ['renameSheet', { name: '' }, 'sheet-name-invalid', sheets, 'Review'],
    ['renameSheet', { name: 'other' }, 'sheet-name-invalid', sheets, 'Review'],
    ['renameSheet', { name: 'hidden' }, 'sheet-name-invalid', sheets, 'Review'],
    ['insertRows', { position: 'above' }, 'host-disabled', [{ name: 'Review', protected: true }], 'Review'],
  ] as const)('refuses %s (%j) with %s on both routes', async (id, args, code, tabs, active) => {
    const file = await hostProposalWorkbook(tabs);
    const inThread = await mountStructure(file);
    const worker = await mountStructure(file, true);
    for (const editor of [worker, inThread]) {
      fireEvent.click(editor.view.getByRole('tab', { name: active }));
      await editor.active(active);
      const before = await editor.snapshot();
      expect(await editor.execute(id, args)).toMatchObject({ ok: false, failure: { code } });
      expect(await editor.snapshot()).toEqual(before);
      expect(await editor.execute('undo', null)).toMatchObject({ ok: false, failure: { code: 'nothing-to-undo' } });
    }
  }, twoMountTimeout);

  it('deletes the sheet active when a command was queued behind a paste', async () => {
    const file = await hostProposalWorkbook(sheets);
    for (const worker of [true, false]) {
      const editor = await mountStructure(file, worker);
      const clipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
      let release!: (text: string) => void;
      const pendingText = new Promise<string>((resolve) => { release = resolve; });
      const readText = mock(() => pendingText);
      Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { readText } });
      try {
        fireEvent.keyDown(editor.view.getByTestId('xlsx-scroll'), {
          key: 'v', shiftKey: worker, ...(isMacPlatform() ? { metaKey: true } : { ctrlKey: true }),
        });
        expect(readText).toHaveBeenCalled();
        await act(async () => {
          const deletion = editor.commands.execute('deleteSheet', null);
          fireEvent.click(editor.view.getByRole('tab', { name: 'Other' }));
          release('pasted');
          expect(await deletion).toEqual({ ok: true, status: 'executed' });
        });
        await editor.active('Other');
        expect(await editor.snapshot()).toEqual({ names: ['Hidden', 'Other', 'Trailing'], active: 'Other', cells: [] });
      } finally {
        release('');
        if (clipboard) Object.defineProperty(navigator, 'clipboard', clipboard);
        else Reflect.deleteProperty(navigator, 'clipboard');
      }
    }
  }, twoMountTimeout);

  it('executes a view command from onChange during a sheet command', async () => {
    let zoom: Promise<XlsxCommandResult> | undefined;
    const editor = await mountStructure(await hostProposalWorkbook(sheets), false, undefined, () => {
      zoom = editor.commands.execute('zoom', { scale: 1.5 });
    });
    expect(await editor.execute('insertSheet', null)).toEqual({ ok: true, status: 'executed' });
    expect(await zoom).toEqual({ ok: true, status: 'executed' });
    await editor.active('Sheet5');
  });

  it('names a picture when deleting the row containing it is refused on a sheet without charts', async () => {
    const bytes = Uint8Array.from(
      atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='),
      (char) => char.charCodeAt(0),
    );
    const { file } = await mediaTestWorkbook([{ name: 'image1.png', extension: 'png', mime: 'image/png', bytes }]);
    const editor = await mountStructure(file);
    const before = await editor.snapshot();
    const nameBox = editor.view.getByTestId('xlsx-name-box') as HTMLInputElement;
    fireEvent.change(nameBox, { target: { value: 'A2' } });
    fireEvent.keyDown(nameBox, { key: 'Enter' });
    await waitFor(() => expect(nameBox.value).toBe('A2'), MOUNTED);

    expect(await editor.execute('deleteRows', null))
      .toMatchObject({ ok: false, failure: { code: 'edit-unsupported' } });
    expect(editor.view.getByTestId('xlsx-input-refusal').textContent).toContain('picture');
    expect(await editor.snapshot()).toEqual(before);
  });

  it('recovers from a structural refusal that names a sheet with a line break', async () => {
    const file = await hostProposalWorkbook([{ name: 'Review' }, { name: 'Other_x000A_Sheet' }]);
    const zip = await JSZip.loadAsync(file);
    const part = zip.file('xl/worksheets/sheet2.xml')!;
    const validation = '<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>Review!A1<x/></formula1></dataValidation></dataValidations>';
    zip.file(part.name, (await part.async('string')).replace('</worksheet>', `${validation}</worksheet>`));
    const editor = await mountStructure(await zip.generateAsync({ type: 'uint8array' }));
    const before = await editor.snapshot();
    expect(before.names).toEqual(['Review', 'Other\nSheet']);
    expect(await editor.execute('renameSheet', { name: 'Renamed' }))
      .toMatchObject({ ok: false, failure: { code: 'edit-unsupported' } });
    expect(editor.view.getByTestId('xlsx-input-refusal').textContent)
      .toBe("This edit can't be applied here. The workbook is unchanged.");
    expect(editor.view.queryByTestId('xlsx-error')).toBeNull();
    expect(await editor.snapshot()).toEqual(before);
  });

  it.each([
    ['insertRows', { position: 'below' }, `A${XLSX_MAX_ROWS}`],
    ['insertColumns', { position: 'right' }, 'XFD1'],
  ] as const)('recovers when %s would extend past the worksheet', async (id, args, cell) => {
    const file = await hostProposalWorkbook(sheets);
    for (const worker of [true, false]) {
      const editor = await mountStructure(file, worker);
      const nameBox = editor.view.getByTestId('xlsx-name-box') as HTMLInputElement;
      fireEvent.change(nameBox, { target: { value: cell } });
      fireEvent.keyDown(nameBox, { key: 'Enter' });
      await waitFor(() => expect(nameBox.value).toBe(cell), MOUNTED);
      expect(await editor.execute(id, args)).toMatchObject({ ok: false, failure: { code: 'edit-unsupported' } });
      expect(editor.view.queryByTestId('xlsx-error')).toBeNull();
      expect(await editor.snapshot()).toEqual(initial);
      expect(await editor.execute('renameSheet', { name: 'Renamed' })).toEqual({ ok: true, status: 'executed' });
    }
  }, twoMountTimeout);

  it.each([
    ['insertSheet', null, 'Sheet5', 'Other', 'Review'],
    ['deleteSheet', null, 'Other', 'Other', 'Other'],
    ['moveSheet', { direction: 'right' }, 'Review', 'Other', 'Review'],
    ['deleteSheet', null, 'Other', null, 'Other'],
  ] as const)('redoes %s (%j), with %s active initially and %s selected after undo', async (id, args, active, switched, restored) => {
    const file = await hostProposalWorkbook(sheets);
    for (const worker of [true, false]) {
      const editor = await mountStructure(file, worker);
      expect(await editor.execute(id, args)).toEqual({ ok: true, status: 'executed' });
      await editor.active(active);
      const expected = await editor.snapshot();
      expect(await editor.execute('undo', null)).toEqual({ ok: true, status: 'executed' });
      await editor.active('Review');
      if (switched) {
        fireEvent.click(editor.view.getByRole('tab', { name: switched }));
        await editor.active(switched);
      }
      const nameBox = editor.view.getByTestId('xlsx-name-box') as HTMLInputElement;
      fireEvent.change(nameBox, { target: { value: 'B3' } });
      fireEvent.keyDown(nameBox, { key: 'Enter' });
      await waitFor(() => expect(nameBox.value).toBe('B3'), MOUNTED);
      expect(await editor.execute('redo', null)).toEqual({ ok: true, status: 'executed' });
      await editor.active(restored);
      expect(await editor.snapshot()).toEqual({ ...expected, active: restored });
      expect(nameBox.value).toBe('A1');
    }
  }, twoMountTimeout);

  it('keeps clipboard and clear commands unavailable in-thread', async () => {
    const editor = await mountStructure(await hostProposalWorkbook(sheets));
    for (const id of ['cut', 'copy', 'paste', 'pastePlainText', 'clearContents'] as const) {
      expect(await editor.execute(id, null)).toMatchObject({ ok: false, failure: { code: 'unsupported-command' } });
    }
    expect(await editor.snapshot()).toEqual(initial);
  });

  it('opens the in-thread tab rename input and commits with Enter', async () => {
    const editor = await mountStructure(await hostProposalWorkbook(sheets));
    expect(await editor.execute('renameSheet', null)).toEqual({ ok: true, status: 'opened' });
    const input = editor.view.getByTestId('xlsx-sheet-rename') as HTMLInputElement;
    expect(input.value).toBe('Review');
    fireEvent.change(input, { target: { value: 'Inline' } });
    fireEvent.keyDown(input, { key: 'Enter' });
    await editor.active('Inline');
    expect(editor.view.queryByTestId('xlsx-sheet-rename')).toBeNull();
    expect(await editor.execute('undo', null)).toEqual({ ok: true, status: 'executed' });
    expect(await editor.snapshot()).toEqual(initial);
  });

  it('cancels rename on Escape and commits on blur', async () => {
    const file = await hostProposalWorkbook(sheets);
    for (const worker of [true, false]) {
      const editor = await mountStructure(file, worker);
      await editor.execute('renameSheet', null);
      let input = editor.view.getByTestId('xlsx-sheet-rename');
      fireEvent.change(input, { target: { value: 'Cancelled' } });
      fireEvent.keyDown(input, { key: 'Escape' });
      fireEvent.blur(input);
      await editor.active('Review');
      expect(await editor.execute('undo', null)).toMatchObject({ ok: false, failure: { code: 'nothing-to-undo' } });
      await editor.execute('renameSheet', null);
      input = editor.view.getByTestId('xlsx-sheet-rename');
      fireEvent.change(input, { target: { value: 'Blurred' } });
      const formula = editor.view.getByTestId('xlsx-formula-input');
      act(() => formula.focus());
      await editor.active('Blurred');
      if (!worker) {
        await act(() => new Promise<void>((resolve) => requestAnimationFrame(() => resolve())));
        expect(document.activeElement).toBe(formula);
      }
    }
  }, twoMountTimeout);

  it('clears inline rename on plugin sheet navigation and on becoming read-only', async () => {
    let context!: XlsxPluginContext<null>;
    const plugin = defineXlsxPlugin<null>({ id: 'structure-navigation', createState: () => null,
      onEvent(current, event) { if (event.type === 'load') context = current; } });
    const editor = await mountStructure(await hostProposalWorkbook(sheets), false, [plugin]);
    await waitFor(() => expect(context).toBeDefined(), MOUNTED);
    const navigate = (sheetId: string, blurred?: HTMLElement) => act(async () => {
      const expectVersion = context.snapshot.version;
      expect(await context.navigation.selectCells({ sheetId, selection: selectionAt({ row: 0, col: 0 }) }, { expectVersion }))
        .toEqual({ ok: true });
      if (blurred) fireEvent.blur(blurred);
    });
    await editor.execute('renameSheet', null);
    const input = editor.view.getByTestId('xlsx-sheet-rename');
    fireEvent.change(input, { target: { value: 'Draft' } });
    await navigate('sheet:2', input);
    await editor.active('Other');
    await navigate('sheet:0');
    expect(editor.view.queryByTestId('xlsx-sheet-rename')).toBeNull();
    await editor.active('Review');
    await editor.execute('renameSheet', null);
    editor.setReadOnly(true);
    expect(editor.view.queryByTestId('xlsx-sheet-rename')).toBeNull();
    editor.setReadOnly(false);
    expect(editor.view.queryByTestId('xlsx-sheet-rename')).toBeNull();
    expect(await editor.snapshot()).toEqual(initial);
  }, twoMountTimeout);

  it('clears inline rename on an internal hyperlink jump', async () => {
    const book = openWorkbook(await hostProposalWorkbook(sheets));
    let file: Uint8Array;
    try {
      book.applyOps([{ type: 'setHyperlinks', sheet: 0,
        hyperlinks: [{ range: { start: LINK_CELL, end: LINK_CELL }, location: 'Other!A1' }] }]);
      file = book.save();
    } finally { book.dispose(); }
    const editor = await mountStructure(file);
    await editor.execute('renameSheet', null);
    fireEvent.change(editor.view.getByTestId('xlsx-sheet-rename'), { target: { value: 'Draft' } });
    fireEvent.click(await editor.view.findByRole('link'));
    await editor.active('Other');
    fireEvent.click(editor.view.getByRole('tab', { name: 'Review' }));
    expect(editor.view.queryByTestId('xlsx-sheet-rename')).toBeNull();
    await editor.active('Review');
    expect((await editor.snapshot()).names).toEqual(initial.names);
  }, twoMountTimeout);

  it.each(['undo', 'redo'] as const)('declines the %s of a row edit from before an unrecorded header rename on both routes', async (id) => {
    const book = openWorkbook(await hostProposalWorkbook(sheets));
    let file: Uint8Array;
    try {
      const catalog = book.readCells({ ranges: [] });
      if (!catalog.ok) throw new Error(catalog.failure.message);
      const target = { sheetId: catalog.sheets[0].sheetId, range: { kind: 'a1' as const, a1: 'C1:C3' } };
      expect(book.applyEdits({ expectVersion: book.version(), steps: [
        { op: 'setCellInputs', target, inputs: [['Amt'], ['1'], ['2']] },
        { op: 'addTable', target, name: 'Amounts' },
      ] })).toMatchObject({ ok: true });
      file = book.save();
    } finally { book.dispose(); }
    const inThread = await mountStructure(file);
    const worker = await mountStructure(file, true);
    for (const editor of [worker, inThread]) {
      expect(await editor.execute('insertRows', { position: 'above' })).toMatchObject({ ok: true });
      if (id === 'redo') expect(await editor.execute('undo', null)).toMatchObject({ ok: true });
      const header = id === 'undo' ? 'C2' : 'C1';
      const catalog = await editor.api.readCells({ ranges: [] });
      if (!catalog.ok) throw new Error(catalog.failure.message);
      const target = { sheetId: catalog.sheets[0].sheetId, range: { kind: 'a1' as const, a1: header } };
      await act(async () => {
        expect(await editor.api.applyEdits({ expectVersion: catalog.version, history: 'none',
          steps: [{ op: 'setCellInputs', target, inputs: [['Quiet']] }] })).toMatchObject({ ok: true, applied: true });
      });
      const renamed = await editor.snapshot();
      expect(renamed.cells).toContain(`Review!${header}=Quiet`);
      expect(await editor.execute(id, null)).toMatchObject({ ok: false, failure: { code: 'edit-unsupported' } });
      await waitFor(() => expect(editor.view.getByTestId('xlsx-input-refusal').textContent)
        .toBe("This edit can't be applied here. The workbook is unchanged."), MOUNTED);
      expect(editor.view.queryByText("Couldn't open this workbook")).toBeNull();
      expect(await editor.snapshot()).toEqual(renamed);
    }
  }, twoMountTimeout);

  it('shows the specific engine refusal after inline rename on both routes', async () => {
    const file = await hostProposalWorkbook(sheets);
    const open = workbookLoader.openWorkbook;
    const opening = spyOn(workbookLoader, 'openWorkbook').mockImplementation((...args) => {
      const handle = open(...args);
      handle.applyOps = () => { throw new Error('chart reference in xl/charts/chart1.xml cannot be safely rewritten'); };
      return handle;
    });
    try {
      for (const worker of [true, false]) {
        const editor = await mountStructure(file, worker);
        await editor.execute('renameSheet', null);
        const input = editor.view.getByTestId('xlsx-sheet-rename');
        fireEvent.change(input, { target: { value: 'Refused' } });
        fireEvent.keyDown(input, { key: 'Enter' });
        await waitFor(() => expect(editor.view.getByTestId('xlsx-input-refusal').textContent)
          .toBe("This edit can't be applied: a chart, picture or shape uses cells it would move. The workbook is unchanged."), MOUNTED);
        expect(await editor.snapshot()).toEqual(initial);
      }
    } finally { opening.mockRestore(); }
  }, twoMountTimeout);
});

describe('XlsxEditor commands', () => {
  const MOD = isMacPlatform() ? { metaKey: true } : { ctrlKey: true };
  const target = { row: 2, col: 0 };

  async function mountCommands(props: Partial<XlsxInThreadEditorProps> = {}) {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    let changes = 0;
    const saves: Uint8Array[] = [];
    const onReady = (ready: XlsxEditorApi) => {
      api = ready;
      mounted.onReady(ready);
    };
    const element = (next: Partial<XlsxInThreadEditorProps> = {}) => (
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={plain.bytes}
        onChange={() => {
          changes += 1;
        }}
        onSave={(bytes) => {
          saves.push(bytes);
        }}
        onReady={onReady}
        {...props}
        {...next}
      />
    );
    const view = render(element());
    await mounted.ready();
    await act(async () => {
      api!.selectCells(0, selectionAt(target));
    });
    const execute = async <K extends XlsxCommandId>(id: K, args: XlsxCommandArgs[K]) => {
      let result!: XlsxCommandResult;
      await act(async () => {
        result = await api!.commands.execute(id, args);
      });
      return result;
    };
    const typeInCell = (value: string) => {
      fireEvent.doubleClick(view.getByTestId('xlsx-scroll'), pointAt(plain, target));
      const editor = view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
      fireEvent.change(editor, { target: { value } });
      return editor;
    };
    return {
      view,
      api: () => api!,
      changes: () => changes,
      saves,
      execute,
      typeInCell,
      rerender: (next: Partial<XlsxInThreadEditorProps>) => view.rerender(element(next)),
      input: () => api!.handle.cell(0, target.row, target.col).input,
    };
  }

  const failure = (result: XlsxCommandResult) => (result.ok ? null : result.failure.code);

  it('exposes one store for the default toolbar and host calls', async () => {
    const editor = await mountCommands();
    const commands = editor.api().commands;
    expect(commands.getState('bold')).toEqual({ enabled: true, active: false });
    expect(await editor.execute('bold', null)).toEqual({ ok: true, status: 'executed' });
    await waitFor(() => expect(commands.getState('bold').active).toBe(true));
    expect(editor.api().handle.selectionFormatting(0, 'A3:A3').bold).toBe(true);
    expect(failure(await editor.execute('searchMenus', null))).toBe('unsupported-command');
    expect(commands.getState('exportPng').enabled).toBe(isPngExportAvailable());
  });

  it('writes a cell draft once before a command, without a second commit on blur', async () => {
    const editor = await mountCommands();
    const input = editor.typeInCell('Bold draft');
    expect(await editor.execute('bold', null)).toEqual({ ok: true, status: 'executed' });
    expect(editor.input()).toBe('Bold draft');
    expect(editor.view.queryByTestId('xlsx-cell-editor')).toBeNull();
    expect(editor.api().handle.selectionFormatting(0, 'A3:A3').bold).toBe(true);
    fireEvent.blur(input);
    expect(editor.changes()).toBe(2);
    expect((editor.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A3');
  });

  it('undoes a formula draft it committed, then refuses a second undo and redoes it', async () => {
    const editor = await mountCommands();
    const before = editor.input();
    fireEvent.change(editor.view.getByTestId('xlsx-formula-input'), {
      target: { value: 'Typed' },
    });
    expect(editor.api().commands.getState('undo').enabled).toBe(true);
    expect(await editor.execute('undo', null)).toEqual({ ok: true, status: 'executed' });
    expect(editor.input()).toBe(before);
    expect(failure(await editor.execute('undo', null))).toBe('nothing-to-undo');
    expect(await editor.execute('redo', null)).toEqual({ ok: true, status: 'executed' });
    expect(editor.input()).toBe('Typed');
    fireEvent.change(editor.view.getByTestId('xlsx-formula-input'), {
      target: { value: 'Later' },
    });
    expect(editor.input()).toBe('Typed');
  });

  it('merges, saves and exports after a pending draft', async () => {
    const editor = await mountCommands();
    await act(async () => {
      editor.api().selectCells(0, { anchor: { row: 2, col: 0 }, focus: { row: 2, col: 1 } });
    });
    fireEvent.change(editor.view.getByTestId('xlsx-formula-input'), {
      target: { value: 'Merged draft' },
    });
    expect(await editor.execute('merge', { value: 'all' })).toEqual({ ok: true, status: 'executed' });
    expect(editor.api().handle.cell(0, 2, 1).input).toBe('Merged draft');
    expect(editor.api().handle.mergedRanges(0, 'A3:B3')).toHaveLength(1);
    await waitFor(() =>
      expect(editor.api().commands.getState('merge', { value: 'unmerge' }).enabled).toBe(true)
    );
    fireEvent.change(editor.view.getByTestId('xlsx-formula-input'), {
      target: { value: 'Saved draft' },
    });
    expect(await editor.execute('save', null)).toEqual({ ok: true, status: 'executed' });
    const reopened = openWorkbook(editor.saves[0]);
    try {
      expect(reopened.cell(0, 2, 0).input).toBe('Saved draft');
      expect(reopened.cell(0, 2, 1).input).toBe('Merged draft');
      expect(reopened.mergedRanges(0, 'A3:B3')).toHaveLength(1);
    } finally {
      reopened.dispose();
    }
  });

  it('keeps a draft that could not be written and does not run the command', async () => {
    const editor = await mountCommands();
    editor.typeInCell('Refused');
    const handle = editor.api().handle;
    const editCell = handle.editCell;
    handle.editCell = () => {
      throw new Error('cell is locked');
    };
    try {
      expect(failure(await editor.execute('bold', null))).toBe('input-failed');
    } finally {
      handle.editCell = editCell;
    }
    const input = editor.view.getByTestId('xlsx-cell-editor') as HTMLInputElement;
    expect(input.value).toBe('Refused');
    expect(handle.selectionFormatting(0, 'A3:A3').bold).toBe(false);
    expect(failure(await editor.execute('bold', null))).toBe('input-failed');
    fireEvent.keyDown(input, { key: 'Enter' });
    expect(editor.input()).toBe('Refused');
    await act(async () => {
      editor.api().selectCells(0, selectionAt(target));
    });
    expect(await editor.execute('bold', null)).toEqual({ ok: true, status: 'executed' });
  });

  it('ends a composition before the command and writes its final text', async () => {
    const editor = await mountCommands();
    const input = editor.typeInCell('日本');
    act(() => input.focus());
    fireEvent.compositionStart(input);
    fireEvent.keyDown(input, { key: 'Enter', keyCode: 229 });
    expect(editor.view.getByTestId('xlsx-cell-editor')).toBe(input);
    let result: Promise<XlsxCommandResult> | undefined;
    let settled = false;
    await act(async () => {
      result = editor.api().commands.execute('italic', null);
      void result.then(() => (settled = true));
    });
    expect(document.activeElement).not.toBe(input);
    await act(async () => {
      await new Promise((resolve) => setTimeout(resolve, 700));
    });
    expect(settled).toBe(false);
    expect(editor.input()).not.toBe('日本語');
    fireEvent.change(input, { target: { value: '日本語' } });
    await act(async () => {
      fireEvent.compositionEnd(input);
      expect(await result!).toEqual({ ok: true, status: 'executed' });
    });
    expect(editor.input()).toBe('日本語');
    expect(editor.api().handle.selectionFormatting(0, 'A3:A3').italic).toBe(true);
    expect(editor.view.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('saves a composed formula draft even when Enter commits it while Save waits', async () => {
    const originalClipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    let resolveClipboard!: (text: string) => void;
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { readText: () => new Promise<string>((resolve) => (resolveClipboard = resolve)) },
    });
    try {
      const editor = await mountCommands();
      await act(async () => {
        editor.api().selectCells(0, selectionAt({ row: 6, col: 4 }));
      });
      fireEvent.keyDown(editor.view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      await act(async () => {
        editor.api().selectCells(0, selectionAt(target));
      });
      const formula = editor.view.getByTestId('xlsx-formula-input') as HTMLInputElement;
      act(() => formula.focus());
      fireEvent.compositionStart(formula);
      fireEvent.change(formula, { target: { value: '日本' } });
      const save = editor.api().commands.execute('save', null);
      fireEvent.change(formula, { target: { value: '日本語' } });
      await act(async () => {
        fireEvent.compositionEnd(formula);
        await new Promise((resolve) => setTimeout(resolve, 0));
      });
      act(() => formula.focus());
      fireEvent.keyDown(formula, { key: 'Enter' });
      await act(async () => resolveClipboard('Pasted'));
      expect(await save).toEqual({ ok: true, status: 'executed' });
      const saved = openWorkbook(editor.saves[0]);
      try {
        expect(saved.cell(0, target.row, target.col).input).toBe('日本語');
        expect(saved.cell(0, 6, 4).input).toBe('Pasted');
      } finally {
        saved.dispose();
      }
    } finally {
      if (originalClipboard) Object.defineProperty(navigator, 'clipboard', originalClipboard);
      else Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  function holdClipboard() {
    const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    const reads: ((text: string) => void)[] = [];
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { readText: () => new Promise<string>((resolve) => reads.push(resolve)) },
    });
    return {
      resolve: (text: string) => reads.shift()!(text),
      restore: () => {
        if (original) Object.defineProperty(navigator, 'clipboard', original);
        else Reflect.deleteProperty(navigator, 'clipboard');
      },
    };
  }

  const oversized = 'x'.repeat(32_768);

  const blocksUntilCorrected = async (leave: 'Enter' | 'clearSelection') => {
    const clipboard = holdClipboard();
    try {
      const editor = await mountCommands();
      fireEvent.keyDown(editor.view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      const formula = editor.view.getByTestId('xlsx-formula-input') as HTMLInputElement;
      const typeAt = async (row: number, col: number, value: string) => {
        await act(async () => {
          editor.api().selectCells(0, selectionAt({ row, col }));
        });
        fireEvent.change(formula, { target: { value } });
      };
      await typeAt(3, 1, oversized);
      fireEvent.keyDown(formula, { key: 'Enter' });
      await typeAt(5, 2, 'Newer');
      await act(async () => clipboard.resolve('Pasted'));
      expect(editor.input()).toBe('Pasted');
      expect(formula.value).toBe('Newer');

      const blocked = await editor.execute('save', null);
      expect(blocked.ok ? null : blocked.failure.code).toBe('input-failed');
      const zoom = await editor.execute('zoom', { scale: 2 });
      expect(zoom.ok ? null : zoom.failure.code).toBe('input-failed');
      expect(editor.saves).toHaveLength(0);
      expect(() => editor.api().save()).toThrow(XlsxSaveRefusedError);

      if (leave === 'Enter') fireEvent.keyDown(formula, { key: 'Enter' });
      else await act(async () => editor.api().clearSelection());
      expect(editor.api().handle.cell(0, 5, 2).input).toBe('Newer');
      await waitFor(() => expect(formula.value).toBe(oversized));
      expect((editor.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B4');
      const stillBlocked = await editor.execute('save', null);
      expect(stillBlocked.ok ? null : stillBlocked.failure.code).toBe('input-failed');

      fireEvent.change(formula, { target: { value: 'Corrected' } });
      fireEvent.keyDown(formula, { key: 'Enter' });
      expect(editor.api().handle.cell(0, 3, 1).input).toBe('Corrected');
      expect(await editor.execute('save', null)).toEqual({ ok: true, status: 'executed' });
      const saved = openWorkbook(editor.saves[0]);
      try {
        expect(saved.cell(0, 3, 1).input).toBe('Corrected');
        expect(saved.cell(0, 5, 2).input).toBe('Newer');
      } finally {
        saved.dispose();
      }
    } finally {
      clipboard.restore();
    }
  };

  it('blocks every command while a rejected entry waits for correction on its own cell', () =>
    blocksUntilCorrected('Enter'));

  it('reopens a rejected entry at its own cell when a host clears the selection', () =>
    blocksUntilCorrected('clearSelection'));

  it('refuses a synchronous save while accepted input waits, and saves it through the command', async () => {
    const clipboard = holdClipboard();
    try {
      const editor = await mountCommands();
      await act(async () => {
        editor.api().selectCells(0, selectionAt({ row: 0, col: 0 }));
      });
      const surface = editor.view.getByTestId('xlsx-scroll');
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await act(async () => {
        editor.api().selectCells(0, selectionAt({ row: 3, col: 1 }));
      });
      fireEvent.keyDown(surface, { key: 'F2' });
      const cell = editor.view.getByTestId('xlsx-cell-editor');
      fireEvent.change(cell, { target: { value: 'Entered' } });
      fireEvent.keyDown(cell, { key: 'Enter' });
      expect(editor.view.queryByTestId('xlsx-cell-editor')).toBeNull();

      let refusal: unknown;
      try {
        editor.api().save();
      } catch (error) {
        refusal = error;
      }
      expect(refusal).toBeInstanceOf(XlsxSaveRefusedError);
      expect((refusal as XlsxSaveRefusedError).code).toBe('input-pending');

      const saving = editor.api().commands.execute('save', null);
      await act(async () => clipboard.resolve('Pasted'));
      expect(await saving).toEqual({ ok: true, status: 'executed' });
      const saved = openWorkbook(editor.saves[0]);
      try {
        expect(saved.cell(0, 0, 0).input).toBe('Pasted');
        expect(saved.cell(0, 3, 1).input).toBe('Entered');
      } finally {
        saved.dispose();
      }
      await act(async () => {
        await new Promise((resolve) => setTimeout(resolve, 0));
      });
      const bytes = editor.api().save();
      const reopened = openWorkbook(bytes);
      try {
        expect(reopened.cell(0, 3, 1).input).toBe('Entered');
      } finally {
        reopened.dispose();
      }
    } finally {
      clipboard.restore();
    }
  });

  for (const caller of ['selectCells', 'clearSelection', 'sheet switch'] as const) {
    it(`queues a correction closed by ${caller} behind the entry it corrects`, async () => {
      const clipboard = holdClipboard();
      try {
        const editor = await mountCommands();
        const surface = editor.view.getByTestId('xlsx-scroll');
        await act(async () => {
          editor.api().selectCells(0, selectionAt({ row: 0, col: 0 }));
        });
        fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
        const typeAt = async (value: string, commit: boolean) => {
          await act(async () => {
            editor.api().selectCells(0, selectionAt({ row: 3, col: 1 }));
          });
          fireEvent.keyDown(surface, { key: 'F2' });
          const cell = editor.view.getByTestId('xlsx-cell-editor');
          act(() => cell.focus());
          fireEvent.change(cell, { target: { value } });
          if (commit) fireEvent.keyDown(cell, { key: 'Enter' });
        };
        await typeAt('first', true);
        await typeAt('corrected', false);
        await act(async () => {
          if (caller === 'selectCells') {
            expect(editor.api().selectCells(0, selectionAt({ row: 5, col: 2 }))).toBe(true);
          } else if (caller === 'clearSelection') {
            editor.api().clearSelection();
          } else {
            fireEvent.click(editor.view.getAllByRole('tab')[1]);
          }
        });
        expect(editor.view.queryByTestId('xlsx-cell-editor')).toBeNull();
        expect(() => editor.api().save()).toThrow(XlsxSaveRefusedError);
        await act(async () => clipboard.resolve('Pasted'));
        await act(async () => {
          await new Promise((resolve) => setTimeout(resolve, 0));
        });
        expect(editor.api().handle.cell(0, 0, 0).input).toBe('Pasted');
        expect(editor.api().handle.cell(0, 3, 1).input).toBe('corrected');
      } finally {
        clipboard.restore();
      }
    });
  }

  it('runs a command on the selection a host set in the same handler', async () => {
    const editor = await mountCommands();
    const api = editor.api();
    let result!: XlsxCommandResult;
    await act(async () => {
      expect(api.selectCells(0, selectionAt({ row: 3, col: 1 }))).toBe(true);
      expect(api.commands.getState('merge')).toMatchObject({ value: { rows: 1, columns: 1 } });
      result = await api.commands.execute('bold', null);
    });
    expect(result).toEqual({ ok: true, status: 'executed' });
    expect(api.handle.selectionFormatting(0, 'B4:B4').bold).toBe(true);
    expect(api.handle.selectionFormatting(0, 'A3:A3').bold).toBe(false);
  });

  it('runs a command on the sheet a host switched to in the same handler', async () => {
    const editor = await mountCommands();
    const api = editor.api();
    let result!: XlsxCommandResult;
    await act(async () => {
      expect(api.selectCells(1, selectionAt({ row: 0, col: 0 }))).toBe(true);
      result = await api.commands.execute('italic', null);
    });
    expect(result).toEqual({ ok: true, status: 'executed' });
    expect(api.handle.selectionFormatting(1, 'A1:A1').italic).toBe(true);
    expect(api.handle.selectionFormatting(0, 'A3:A3').italic).toBe(false);
    expect(api.handle.selectionFormatting(0, 'A1:A1').italic).toBe(false);
  });

  it('keeps a queued entry on its cell and runs a command on the newly set selection', async () => {
    const clipboard = holdClipboard();
    try {
      const editor = await mountCommands();
      const api = editor.api();
      const surface = editor.view.getByTestId('xlsx-scroll');
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 0, col: 0 }));
      });
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 3, col: 1 }));
      });
      fireEvent.keyDown(surface, { key: 'F2' });
      const cell = editor.view.getByTestId('xlsx-cell-editor');
      fireEvent.change(cell, { target: { value: 'Queued entry' } });
      fireEvent.keyDown(cell, { key: 'Enter' });
      let bold!: Promise<XlsxCommandResult>;
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 5, col: 2 }));
        bold = api.commands.execute('bold', null);
      });
      await act(async () => clipboard.resolve('Pasted'));
      expect(await bold).toEqual({ ok: true, status: 'executed' });
      expect(api.handle.cell(0, 3, 1).input).toBe('Queued entry');
      expect(api.handle.selectionFormatting(0, 'C6:C6').bold).toBe(true);
      expect(api.handle.selectionFormatting(0, 'B4:B4').bold).toBe(false);
      expect(api.handle.selectionFormatting(0, 'B5:B5').bold).toBe(false);
    } finally {
      clipboard.restore();
    }
  });

  function holdClipboardWrite() {
    const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    const writes: { text: string; resolve: () => void }[] = [];
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        writeText: (text: string) =>
          new Promise<void>((resolve) => writes.push({ text, resolve })),
      },
    });
    return {
      writes,
      restore: () => {
        if (original) Object.defineProperty(navigator, 'clipboard', original);
        else Reflect.deleteProperty(navigator, 'clipboard');
      },
    };
  }

  it('clears only the range and sheet a cut started on', async () => {
    const clipboard = holdClipboardWrite();
    try {
      const editor = await mountCommands();
      const api = editor.api();
      const surface = editor.view.getByTestId('xlsx-scroll');
      api.handle.editCells(0, [
        { row: 0, col: 0, input: 'Cut me' },
        { row: 3, col: 1, input: 'Keep me' },
      ]);
      api.handle.editCells(1, [{ row: 0, col: 0, input: 'Other sheet' }]);
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 0, col: 0 }));
      });
      fireEvent.keyDown(surface, { key: 'x', ctrlKey: true });
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 3, col: 1 }));
      });
      await act(async () => clipboard.writes[0].resolve());
      expect(clipboard.writes[0].text).toBe('Cut me');
      expect(api.handle.cell(0, 0, 0).input).toBe('');
      expect(api.handle.cell(0, 3, 1).input).toBe('Keep me');

      fireEvent.keyDown(surface, { key: 'x', ctrlKey: true });
      await act(async () => {
        api.selectCells(1, selectionAt({ row: 0, col: 0 }));
      });
      await act(async () => clipboard.writes[1].resolve());
      expect(clipboard.writes[1].text).toBe('Keep me');
      expect(api.handle.cell(0, 3, 1).input).toBe('');
      expect(api.handle.cell(1, 0, 0).input).toBe('Other sheet');
    } finally {
      clipboard.restore();
    }
  });

  it('copies the range a host selected in the same handler', async () => {
    const clipboard = holdClipboardWrite();
    try {
      const editor = await mountCommands();
      const api = editor.api();
      const surface = editor.view.getByTestId('xlsx-scroll');
      api.handle.editCells(0, [
        { row: 0, col: 0, input: 'First' },
        { row: 3, col: 1, input: 'Second' },
      ]);
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 0, col: 0 }));
      });
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 3, col: 1 }));
        fireEvent.keyDown(surface, { key: 'c', ctrlKey: true });
      });
      expect(clipboard.writes.map((write) => write.text)).toEqual(['Second']);
    } finally {
      clipboard.restore();
    }
  });

  for (const key of ['c', 'Delete'] as const) it(`${key === 'c' ? 'copies' : 'clears'} a Ctrl+A sheet selection through its used cells`, async () => {
    const clipboard = holdClipboardWrite();
    try {
      const editor = await mountCommands();
      const api = editor.api();
      const surface = editor.view.getByTestId('xlsx-scroll');
      api.handle.editCells(0, [
        { row: 0, col: 0, input: 'First' },
        { row: 3, col: 1, input: 'Second' },
      ]);
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 40, col: 20 }));
      });
      await act(async () => {
        fireEvent.keyDown(surface, { key: 'a', ctrlKey: true });
      });
      await act(async () => {
        fireEvent.keyDown(surface, key === 'c' ? { key, ctrlKey: true } : { key });
      });
      if (key === 'Delete') {
        await waitFor(() => expect(api.handle.cell(0, 3, 1).input).toBe(''));
        expect(api.handle.cell(0, 0, 0).input).toBe('');
        return;
      }
      const rows = clipboard.writes[0]!.text.split(/\r?\n/).map((row) => row.split('\t'));
      expect(rows[0]![0]).toBe('First');
      expect(rows[3]![1]).toBe('Second');
      expect(rows.length).toBeLessThan(1_000);
    } finally {
      clipboard.restore();
    }
  });

  const keepsRejectedOnItsSheet = async (back: 'tab' | 'selectCells') => {
    const source = openWorkbook(plain.bytes.slice());
    source.applyOps([{ type: 'addSheet', index: 1, name: 'Second' }]);
    const file = source.save();
    source.dispose();
    const clipboard = holdClipboard();
    try {
      const editor = await mountCommands({ file });
      fireEvent.keyDown(editor.view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      const formula = editor.view.getByTestId('xlsx-formula-input') as HTMLInputElement;
      await act(async () => {
        editor.api().selectCells(0, selectionAt({ row: 3, col: 1 }));
      });
      fireEvent.change(formula, { target: { value: oversized } });
      fireEvent.keyDown(formula, { key: 'Enter' });
      const tabs = editor.view.getAllByRole('tab');
      await act(async () => {
        fireEvent.click(tabs[1]);
      });
      fireEvent.change(formula, { target: { value: 'On the second sheet' } });
      await act(async () => clipboard.resolve('Pasted'));
      expect(formula.value).toBe('On the second sheet');

      fireEvent.keyDown(formula, { key: 'Enter' });
      expect(editor.api().handle.cell(1, 0, 0).input).toBe('On the second sheet');
      expect(formula.value).not.toBe(oversized);
      expect(editor.view.queryByTestId('xlsx-cell-editor')).toBeNull();
      const blocked = await editor.execute('save', null);
      expect(blocked.ok ? null : blocked.failure.code).toBe('input-failed');
      expect(editor.api().handle.cell(0, 3, 1).input).not.toBe('On the second sheet');
      expect(editor.api().handle.cell(0, 3, 1).input).not.toBe(oversized);

      await act(async () => {
        if (back === 'tab') fireEvent.click(editor.view.getAllByRole('tab')[0]);
        else editor.api().selectCells(0, selectionAt({ row: 0, col: 0 }));
      });
      await waitFor(() => expect(formula.value).toBe(oversized));
      expect((editor.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('B4');
      fireEvent.keyDown(formula, { key: 'Escape' });
      expect(await editor.execute('save', null)).toEqual({ ok: true, status: 'executed' });
      const saved = openWorkbook(editor.saves[0]);
      try {
        expect(saved.cell(0, 3, 1).input).not.toBe(oversized);
        expect(saved.cell(1, 0, 0).input).toBe('On the second sheet');
      } finally {
        saved.dispose();
      }
    } finally {
      clipboard.restore();
    }
  };

  it('keeps a rejected entry on its own sheet and lets Escape discard it', () =>
    keepsRejectedOnItsSheet('tab'));

  it('reopens a rejected entry at its own cell when a host selects its sheet', () =>
    keepsRejectedOnItsSheet('selectCells'));

  it('never reopens a rejected entry whose correction a host selection queued', async () => {
    const clipboard = holdClipboard();
    try {
      const editor = await mountCommands();
      const formula = editor.view.getByTestId('xlsx-formula-input') as HTMLInputElement;
      const nameBox = editor.view.getByTestId('xlsx-name-box') as HTMLInputElement;
      await act(async () => {
        editor.api().selectCells(0, selectionAt({ row: 3, col: 1 }));
      });
      fireEvent.change(formula, { target: { value: oversized } });
      fireEvent.keyDown(formula, { key: 'Enter' });
      expect(formula.value).toBe(oversized);
      fireEvent.keyDown(editor.view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      fireEvent.change(formula, { target: { value: 'Corrected' } });
      let selected: boolean | undefined;
      await act(async () => {
        selected = editor.api().selectCells(0, selectionAt({ row: 0, col: 0 }));
      });
      expect(selected).toBe(true);
      expect(nameBox.value).toBe('A1');
      expect(formula.value).not.toBe(oversized);

      await act(async () => clipboard.resolve('Pasted'));
      expect(editor.api().handle.cell(0, 3, 1).input).toBe('Corrected');
      expect(nameBox.value).toBe('A1');
      expect(formula.value).not.toBe(oversized);
      expect(await editor.execute('save', null)).toEqual({ ok: true, status: 'executed' });
    } finally {
      clipboard.restore();
    }
  });

  it('fires onReady only once the workbook painted its first frame', async () => {
    const target = cellRect(plain.grid, 3, 0)!;
    const point = { x: target.x + target.w / 2, y: target.y + target.h / 2 };
    const getRect = HTMLCanvasElement.prototype.getBoundingClientRect;
    HTMLCanvasElement.prototype.getBoundingClientRect = () => new DOMRect(0, 0, VIEWPORT.width, VIEWPORT.height);
    const hits: unknown[] = [];
    const props = { onReady: (ready: XlsxEditorApi) => { hits.push(ready.getPositionAtPoint(point.x, point.y)); } };
    try {
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} {...props} file={plain.bytes.slice()} />);
      await waitFor(() => expect(hits).toHaveLength(1), MOUNTED);
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} {...props} file={plain.bytes.slice()} />);
      await waitFor(() => expect(hits).toHaveLength(2), MOUNTED);
      expect(hits).toEqual([{ sheet: 0, row: 3, col: 0 }, { sheet: 0, row: 3, col: 0 }]);
    } finally {
      HTMLCanvasElement.prototype.getBoundingClientRect = getRect;
    }
  });

  it('fires onReady once and shows the error when the first frame cannot be painted', async () => {
    const paint = spyOn(xlsx, 'paintDisplayList').mockImplementation(() => {
      throw new Error('pattern tile has no context');
    });
    const ready: XlsxEditorApi[] = [];
    try {
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
        onReady={(api) => { ready.push(api); }} />);
      await waitFor(() => expect(ready).toHaveLength(1), MOUNTED);
      expect(view.getByTestId('xlsx-render-error').textContent).toContain('pattern tile has no context');
      paint.mockRestore();
      fireEvent.scroll(view.getByTestId('xlsx-scroll'));
      await act(async () => { await new Promise((resolve) => setTimeout(resolve, 50)); });
      expect(ready).toHaveLength(1);
    } finally {
      paint.mockRestore();
    }
  });

  it('prints a replacement workbook only after it painted', async () => {
    let paints = 0;
    const getContext = HTMLCanvasElement.prototype.getContext;
    HTMLCanvasElement.prototype.getContext = (() => {
      paints += 1;
      return stubContext();
    }) as unknown as HTMLCanvasElement['getContext'];
    const print = window.print;
    let paintsAtPrint: number | null = null;
    window.print = () => {
      paintsAtPrint = paints;
    };
    try {
      const mounted = readySignal<XlsxEditorApi>();
      const view = render(
        <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
          file={plain.bytes.slice()}
          onReady={mounted.onReady}
        />
      );
      await mounted.ready();
      let printing: Promise<XlsxCommandResult> | undefined;
      const replacement = readySignal<XlsxEditorApi>(getConfig().asyncUtilTimeout);
      paints = 0;
      view.rerender(
        <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
          file={charted.bytes.slice()}
          onReady={(ready) => {
            printing = ready.commands.execute('print', null);
            replacement.onReady(ready);
          }}
        />
      );
      await replacement.ready();
      expect(await printing!).toEqual({ ok: true, status: 'executed' });
      expect(paintsAtPrint ?? 0).toBeGreaterThan(0);
    } finally {
      HTMLCanvasElement.prototype.getContext = getContext;
      window.print = print;
    }
  });

  it('fails a command waiting on a composition whose input went away', async () => {
    const editor = await mountCommands();
    const input = editor.typeInCell('日本');
    fireEvent.compositionStart(input);
    let result: Promise<XlsxCommandResult> | undefined;
    await act(async () => {
      result = editor.api().commands.execute('italic', null);
    });
    await act(async () => editor.rerender({ readOnly: true }));
    await act(async () => {
      const outcome = await result!;
      expect(outcome.ok ? null : outcome.failure.code).toBe('input-failed');
    });
    expect(editor.api().handle.selectionFormatting(0, 'A3:A3').italic).toBe(false);
  });

  it('fails a command whose preceding chart move could not land', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const saves: Uint8Array[] = [];
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={charted.bytes.slice()}
        onSave={(bytes) => {
          saves.push(bytes);
        }}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
      />
    );
    await mounted.ready();
    const surface = view.getByTestId('xlsx-scroll');
    const [chart] = charted.charts;
    await waitFor(() => {
      fireEvent.mouseDown(surface, chartCenter(chart));
      fireEvent.mouseUp(window, chartCenter(chart));
      expect(view.queryByTestId('xlsx-chart-selection')).not.toBeNull();
    }, MOUNTED);
    await act(async () => {
      fireEvent.keyDown(surface, { key: 'ArrowRight' });
    });
    const moveChart = api!.handle.moveChart;
    api!.handle.moveChart = () => {
      throw new Error('anchor refused');
    };
    let result!: XlsxCommandResult;
    try {
      await act(async () => {
        result = await api!.commands.execute('save', null);
      });
    } finally {
      api!.handle.moveChart = moveChart;
    }
    expect(result.ok ? null : result.failure.code).toBe('input-failed');
    expect(saves).toHaveLength(0);
  });

  for (const source of ['cell', 'formula'] as const) {
    it(`writes a ${source} draft before formatting, borders and export`, async () => {
      const clicks: string[] = [];
      const click = HTMLAnchorElement.prototype.click;
      HTMLAnchorElement.prototype.click = function (this: HTMLAnchorElement) {
        clicks.push(this.download);
      };
      try {
        const editor = await mountCommands({ fileName: 'report.xlsx', defaultFonts: false });
        const type = (value: string) =>
          source === 'cell'
            ? editor.typeInCell(value)
            : fireEvent.change(editor.view.getByTestId('xlsx-formula-input'), {
                target: { value },
              });
        type('Styled');
        expect(await editor.execute('borderStyle', { value: 'dashed' })).toEqual({
          ok: true,
          status: 'noop',
        });
        expect(editor.input()).toBe('Styled');
        type('Framed');
        expect(await editor.execute('borderColor', { color: '#ff0000' })).toEqual({
          ok: true,
          status: 'noop',
        });
        expect(editor.input()).toBe('Framed');
        expect(await editor.execute('borderPreset', { value: 'outer' })).toEqual({
          ok: true,
          status: 'executed',
        });
        const formatting = editor.api().handle.selectionFormatting(0, 'A3:A3');
        expect([editor.input(), formatting.borderStyle, formatting.borderColor]).toEqual([
          'Framed',
          'dashed',
          '#ff0000',
        ]);
        expect(editor.api().commands.getState('borderStyle').value).toBe('dashed');
        type('Exported');
        const exported: unknown[] = [];
        const handle = editor.api().handle;
        const renderPng = handle.renderPng;
        handle.renderPng = (target) => {
          exported.push({ target, input: handle.cell(0, 2, 0).input });
          return Promise.resolve(Uint8Array.of(137, 80, 78, 71));
        };
        try {
          expect(await editor.execute('exportPng', null)).toEqual({ ok: true, status: 'executed' });
        } finally { handle.renderPng = renderPng; }
        expect(editor.input()).toBe('Exported');
        expect(clicks).toEqual(['report.png']);
        expect(exported).toEqual([{ target: { sheet: 0, viewport: expect.any(Object) }, input: 'Exported' }]);
      } finally {
        HTMLAnchorElement.prototype.click = click;
      }
    });
  }

  it('exports a PNG with no font of its own to load when configureFonts turns font downloads off', async () => {
    const { configureFonts, resetFontOptionsForTests } = await import('@betteroffice/fonts/options');
    const click = HTMLAnchorElement.prototype.click;
    HTMLAnchorElement.prototype.click = () => {};
    configureFonts({ fontSource: 'backstop' });
    try {
      const editor = await mountCommands();
      const handle = editor.api().handle;
      const renderPng = handle.renderPng;
      const fonts: unknown[] = [];
      handle.renderPng = async (_target, options) => { fonts.push(options?.fonts); return Uint8Array.of(137, 80, 78, 71); };
      try {
        expect(await editor.execute('exportPng', null)).toEqual({ ok: true, status: 'executed' });
      } finally { handle.renderPng = renderPng; }
      expect(fonts).toEqual([[]]);
    } finally {
      resetFontOptionsForTests();
      HTMLAnchorElement.prototype.click = click;
    }
  });

  it('captures a paint format, applies it to the next selection and resets on read-only or reopen', async () => {
    const editor = await mountCommands();
    await editor.execute('bold', null);
    expect(await editor.execute('paintFormat', null)).toEqual({ ok: true, status: 'executed' });
    await waitFor(() => expect(editor.api().commands.getState('paintFormat').active).toBe(true));
    const surface = editor.view.getByTestId('xlsx-scroll');
    const next = pointAt(plain, { row: 3, col: 1 });
    await act(async () => {
      fireEvent.mouseDown(surface, next);
      fireEvent.mouseUp(window, next);
    });
    const painted = (editor.view.getByTestId('xlsx-name-box') as HTMLInputElement).value;
    expect(painted).not.toBe('A3');
    await waitFor(() =>
      expect(editor.api().handle.selectionFormatting(0, `${painted}:${painted}`).bold).toBe(true)
    );
    expect(editor.api().commands.getState('paintFormat').active).toBe(false);

    await editor.execute('paintFormat', null);
    await act(async () => editor.rerender({ readOnly: true }));
    await act(async () => editor.rerender({ readOnly: false }));
    expect(editor.api().commands.getState('paintFormat').active).toBe(false);

    await editor.execute('paintFormat', null);
    await act(async () => editor.rerender({ file: plain.bytes.slice() }));
    await waitFor(() => expect(editor.api().commands.getState('bold').enabled).toBe(true));
    expect(editor.api().commands.getState('paintFormat').active).toBe(false);
  });

  it('reports the workbook lifecycle and fails commands of a replaced workbook', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    let committed: XlsxCommandStore | undefined;
    function Probe() {
      const store = useXlsxCommands();
      useEffect(() => { committed = store; }, [store]);
      return null;
    }
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} toolbar={<Probe />} />);
    await waitFor(() => expect(committed).toBeDefined());
    const store = committed!;
    const code = (state: { enabled: boolean; disabledReason?: { code: string } }) =>
      state.enabled ? null : state.disabledReason!.code;
    expect(code(store.getState('save'))).toBe('no-document');
    view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
      onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
    expect(code(store.getState('save'))).toBe('document-loading');
    await mounted.ready();
    await waitFor(() => expect(store.getState('save').enabled).toBe(true));
    expect(api!.commands).toBe(store);
  });

  it('keeps a failed Enter commit open in the editor, also through host selection calls', async () => {
    const editor = await mountCommands();
    const input = editor.typeInCell('Locked');
    const handle = editor.api().handle;
    const editCell = handle.editCell;
    handle.editCell = () => {
      throw new Error('cell is locked');
    };
    let selected: boolean | undefined;
    try {
      fireEvent.keyDown(input, { key: 'Enter' });
      await act(async () => {
        selected = editor.api().selectCells(0, selectionAt({ row: 5, col: 2 }));
        editor.api().clearSelection();
      });
    } finally {
      handle.editCell = editCell;
    }
    expect(selected).toBe(false);
    expect((editor.view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('Locked');
    expect((editor.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A3');
    fireEvent.keyDown(editor.view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(editor.input()).toBe('Locked');
  });

  it('writes pastes, Enter commits and commands in the order they were accepted', async () => {
    const reads: ((text: string) => void)[] = [];
    const originalClipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        readText: () => new Promise<string>((resolve) => reads.push(resolve)),
      },
    });
    try {
      const editor = await mountCommands();
      const surface = editor.view.getByTestId('xlsx-scroll');
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      const save = editor.api().commands.execute('save', null);
      await act(async () => {
        editor.api().selectCells(0, selectionAt({ row: 3, col: 1 }));
      });
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      await act(async () => reads[1]('Second'));
      expect(editor.api().handle.cell(0, 3, 1).input).not.toBe('Second');
      await act(async () => reads[0]('First'));
      expect(await save).toEqual({ ok: true, status: 'executed' });
      const saved = openWorkbook(editor.saves[0]);
      try {
        expect(saved.cell(0, 2, 0).input).toBe('First');
        expect(saved.cell(0, 3, 1).input).not.toBe('Second');
      } finally {
        saved.dispose();
      }
      await waitFor(() => expect(editor.api().handle.cell(0, 3, 1).input).toBe('Second'));

      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      const input = editor.typeInCell('Queued');
      fireEvent.keyDown(input, { key: 'Enter' });
      expect(editor.view.queryByTestId('xlsx-cell-editor')).toBeNull();
      const handle = editor.api().handle;
      const editCell = handle.editCell;
      handle.editCell = () => {
        throw new Error('cell is locked');
      };
      const bold = editor.api().commands.execute('bold', null);
      try {
        await act(async () => reads[2]('Third'));
        const result = await bold;
        expect(result.ok ? null : result.failure.code).toBe('input-failed');
      } finally {
        handle.editCell = editCell;
      }
      await waitFor(() =>
        expect((editor.view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('Queued')
      );
    } finally {
      if (originalClipboard) Object.defineProperty(navigator, 'clipboard', originalClipboard);
      else Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('refuses a queued cell command whose selection moved, and a color picked for another selection', async () => {
    const originalClipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    let resolveClipboard!: (text: string) => void;
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { readText: () => new Promise<string>((resolve) => (resolveClipboard = resolve)) },
    });
    try {
      const editor = await mountCommands();
      fireEvent.keyDown(editor.view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      const bold = editor.api().commands.execute('bold', null);
      await act(async () => resolveClipboard('A\tB'));
      const result = await bold;
      expect(result.ok ? null : result.failure.code).toBe('target-changed');
      expect(editor.api().handle.selectionFormatting(0, 'A3:B3').bold).toBe(false);

      const picker = editor.view.getByLabelText('Text color', { selector: 'input' });
      fireEvent.click(picker);
      await act(async () => {
        editor.api().selectCells(0, selectionAt({ row: 5, col: 2 }));
      });
      await act(async () => {
        fireEvent.change(picker, { target: { value: '#ff0000' } });
      });
      expect(editor.api().handle.selectionFormatting(0, 'C6:C6').textColor).toBe('#000000');
      fireEvent.click(picker);
      await act(async () => {
        fireEvent.change(picker, { target: { value: '#00ff00' } });
      });
      await waitFor(() =>
        expect(editor.api().handle.selectionFormatting(0, 'C6:C6').textColor).toBe('#00ff00')
      );
    } finally {
      if (originalClipboard) Object.defineProperty(navigator, 'clipboard', originalClipboard);
      else Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('prints only once the canvas shows the text written before it', async () => {
    const painted: string[] = [];
    const getContext = HTMLCanvasElement.prototype.getContext;
    HTMLCanvasElement.prototype.getContext = (() => ({
      ...stubContext(),
      fillText: (text: string) => painted.push(text),
    })) as unknown as HTMLCanvasElement['getContext'];
    const print = window.print;
    let printedWith: boolean | null = null;
    window.print = () => {
      printedWith = painted.includes('Printed draft');
    };
    try {
      const editor = await mountCommands();
      fireEvent.change(editor.view.getByTestId('xlsx-formula-input'), {
        target: { value: 'Printed draft' },
      });
      painted.length = 0;
      const printing = editor.api().commands.execute('print', null);
      expect(printedWith).toBeNull();
      await waitFor(() => expect(printedWith).not.toBeNull());
      expect(printedWith === true).toBe(true);
      expect(await printing).toEqual({ ok: true, status: 'executed' });

      printedWith = null;
      const handle = editor.api().handle;
      const displayList = handle.displayList;
      handle.displayList = () => {
        throw new Error('render failed');
      };
      try {
        fireEvent.change(editor.view.getByTestId('xlsx-formula-input'), {
          target: { value: 'Unpainted' },
        });
        const failed = await editor.api().commands.execute('print', null);
        expect(failed.ok ? null : failed.failure.code).toBe('render-failed');
        expect(printedWith).toBeNull();
      } finally {
        handle.displayList = displayList;
      }
    } finally {
      HTMLCanvasElement.prototype.getContext = getContext;
      window.print = print;
    }
  });

  it('keeps replacement formula bars read-only without a writable cell', async () => {
    const host = (
      <EditorToolbar mode="commands">
        <EditorToolbar.FormulaBar />
      </EditorToolbar>
    );
    const editor = await mountCommands({ toolbar: host, readOnly: true });
    const formula = editor.view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    expect(formula.readOnly).toBe(true);
    const before = editor.input();
    fireEvent.change(formula, { target: { value: 'Blocked' } });
    await act(async () => editor.rerender({ toolbar: host, readOnly: false }));
    expect(formula.readOnly).toBe(false);
    expect(formula.value).toBe(before);
    expect(await editor.execute('save', null)).toEqual({ ok: true, status: 'executed' });
    expect(editor.input()).toBe(before);
  });

  it('dispatches shortcuts from the grid and keeps text undo in the cell editor', async () => {
    const editor = await mountCommands();
    const surface = editor.view.getByTestId('xlsx-scroll');
    await act(async () => {
      fireEvent.keyDown(surface, { key: 'b', ...MOD });
    });
    await waitFor(() =>
      expect(editor.api().handle.selectionFormatting(0, 'A3:A3').bold).toBe(true)
    );
    const input = editor.typeInCell('Shortcut draft');
    await act(async () => {
      fireEvent.keyDown(input, { key: 'z', ...MOD });
    });
    expect(editor.view.getByTestId('xlsx-cell-editor')).toBe(input);
    expect(editor.input()).not.toBe('Shortcut draft');
    await act(async () => {
      fireEvent.keyDown(input, { key: 's', ...MOD });
    });
    await waitFor(() => expect(editor.saves).toHaveLength(1));
    expect(editor.input()).toBe('Shortcut draft');
    const reopened = openWorkbook(editor.saves[0]);
    try {
      expect(reopened.cell(0, target.row, target.col).input).toBe('Shortcut draft');
    } finally {
      reopened.dispose();
    }
  });

  it('waits for an accepted paste, and fails once the workbook is replaced', async () => {
    const originalClipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    let resolveClipboard!: (text: string) => void;
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: {
        readText: () =>
          new Promise<string>((resolve) => {
            resolveClipboard = resolve;
          }),
      },
    });
    try {
      const editor = await mountCommands();
      const before = editor.input();
      const surface = editor.view.getByTestId('xlsx-scroll');
      fireEvent.keyDown(surface, { key: 'v', ...{ ctrlKey: true } });
      const undo = editor.api().commands.execute('undo', null);
      await act(async () => resolveClipboard('Pasted'));
      expect(await undo).toEqual({ ok: true, status: 'executed' });
      expect(editor.input()).toBe(before);

      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      const bold = editor.api().commands.execute('bold', null);
      await act(async () => {
        editor.rerender({ file: plain.bytes.slice() });
      });
      await act(async () => resolveClipboard('Late'));
      expect(failure(await bold)).toBe('document-replaced');
    } finally {
      if (originalClipboard) Object.defineProperty(navigator, 'clipboard', originalClipboard);
      else Reflect.deleteProperty(navigator, 'clipboard');
    }
  });

  it('refuses a command during an unfinished chart drag and lands a nudge before undo', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const view = render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={charted.bytes.slice()}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
      />
    );
    await mounted.ready();
    const surface = view.getByTestId('xlsx-scroll');
    const [chart] = charted.charts;
    await waitFor(() => {
      fireEvent.mouseDown(surface, chartCenter(chart));
      expect(view.queryByTestId('xlsx-chart-selection')).not.toBeNull();
    }, MOUNTED);
    let result!: XlsxCommandResult;
    await act(async () => {
      result = await api!.commands.execute('save', null);
    });
    expect(failure(result)).toBe('gesture-active');
    expect(api!.commands.getState('bold').enabled).toBe(false);
    fireEvent.mouseUp(window, chartCenter(chart));

    await act(async () => {
      fireEvent.keyDown(surface, { key: 'ArrowRight', shiftKey: true });
    });
    await act(async () => {
      result = await api!.commands.execute('undo', null);
    });
    expect(result).toEqual({ ok: true, status: 'executed' });
    const after = api!.handle
      .displayList({ x: 0, y: 0, ...VIEWPORT })
      .charts!.find((candidate) => candidate.id === chart.id)!;
    expect(after.rect.x).toBe(chart.rect.x);
    expect(api!.commands.getState('undo').enabled).toBe(false);
  });

  it('gates writes when read-only while saving stays available', async () => {
    const editor = await mountCommands();
    await act(async () => editor.rerender({ readOnly: true }));
    const bold = editor.api().commands.getState('bold');
    expect(bold.enabled ? null : bold.disabledReason.code).toBe('read-only');
    expect(failure(await editor.execute('undo', null))).toBe('read-only');
    expect(await editor.execute('save', null)).toEqual({ ok: true, status: 'executed' });
  });

  it('enables merging while collaborating', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    render(
      <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
        file={plain.bytes.slice()}
        collaboration={{}}
        onReady={(ready) => {
          api = ready;
          mounted.onReady(ready);
        }}
      />
    );
    await mounted.ready();
    await act(async () => {
      api!.selectCells(0, { anchor: { row: 0, col: 0 }, focus: { row: 1, col: 1 } });
    });
    const merge = api!.commands.getState('merge', { value: 'all' });
    expect(merge.enabled ? null : merge.disabledReason.code).toBeNull();
  });

  it('allows host proposal review in a read-only editor only when opted in', async () => {
    const editor = await mountCommands({ file: await hostProposalWorkbook(), readOnly: true, allowHostProposals: true });
    expect(editor.view.getByTestId('xlsx-proposals-button').getAttribute('aria-label')).toBe('Agent proposals');
    const api = editor.api();
    let result!: Awaited<ReturnType<NonNullable<XlsxEditorApi['proposeChanges']>>>;
    await act(async () => {
      result = await api.proposeChanges!({ agentId: 'Host agent',
        edits: [{ sheet: 0, row: 6, col: 4, input: '12' }] });
    });
    if (!result.ok) throw new Error(result.failure.message);
    const id = result.proposal.id;
    await editor.execute('proposalsPanel', { open: true });
    expect(editor.view.getByTestId('xlsx-proposals-panel').textContent).toContain('Host agent');
    expect(failure(await editor.execute('bold', null))).toBe('read-only');
    expect(failure(await editor.execute('undo', null))).toBe('read-only');
    const batch = { expectVersion: api.handle.version(), steps: [{ op: 'setCellInputs' as const,
      target: { sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'E7' } }, inputs: [['99']] }] };
    await expect(api.applyEdits(batch)).resolves.toMatchObject({ ok: false, failure: { code: 'read-only' } });
    await expect(api.validateEdits(batch)).resolves.toMatchObject({ ok: false, failure: { code: 'read-only' } });
    expect(await editor.execute('proposalAccept', { proposalId: id })).toEqual({ ok: true, status: 'executed' });
    expect(api.handle.cell(0, 6, 4).input).toBe('12');
    await act(async () => editor.rerender({ readOnly: true, allowHostProposals: false }));
    await expect(api.proposeChanges!({ agentId: 'Host agent', edits: [] }))
      .resolves.toMatchObject({ ok: false, failure: { code: 'read-only' } });
  });

  it('accepts, refuses stale and force-applies proposals through commands', async () => {
    const editor = await mountCommands();
    const workbook = editor.api().handle;
    const stage = async (input: string) => {
      let id = '';
      await act(async () => {
        id = workbook.propose('Audit agent', null, [{ sheet: 0, row: 6, col: 4, input }]).id;
        editor.api().refreshProposals();
      });
      return id;
    };
    const first = await stage('12');
    expect(editor.api().commands.getState('proposalsPanel').value).toBe(1);
    expect(editor.view.getByTestId('xlsx-proposals-button').getAttribute('aria-label')).toBe('Agent proposals: 1');
    expect(await editor.execute('proposalAccept', { proposalId: first })).toEqual({
      ok: true,
      status: 'executed',
    });
    expect(workbook.cell(0, 6, 4).input).toBe('12');
    expect(failure(await editor.execute('proposalReject', { proposalId: first }))).toBe(
      'proposal-not-found'
    );

    const second = await stage('42');
    await act(async () => {
      workbook.editCell(0, 6, 4, '99');
      editor.api().refreshProposals();
    });
    expect(failure(await editor.execute('proposalAccept', { proposalId: second }))).toBe(
      'proposal-stale'
    );
    expect(await editor.execute('proposalsPanel', null)).toEqual({ ok: true, status: 'executed' });
    await waitFor(() => editor.view.getByTestId('xlsx-proposal-stale'));
    expect(workbook.listProposals()[0]?.forceBlocked).not.toBe(true);
    expect(editor.view.getByTestId('xlsx-proposal-force').getAttribute('aria-disabled')).toBeNull();
    expect(editor.view.queryByTestId('xlsx-proposal-force-blocked')).toBeNull();
    expect(
      await editor.execute('proposalAccept', { proposalId: second, force: true })
    ).toEqual({ ok: true, status: 'executed' });
    expect(workbook.cell(0, 6, 4).input).toBe('42');
  });

  it('shows a deleted proposal as stale before acceptance and retains it through undo', async () => {
    const editor = await mountCommands();
    const workbook = editor.api().handle;
    let id = '';
    await act(async () => {
      id = workbook.propose('Audit agent', null, [{ sheet: 0, row: 6, col: 4, input: '42' }]).id;
      workbook.applyOps([{ type: 'deleteRows', sheet: 0, at: 6, count: 1 }]);
      editor.api().refreshProposals();
    });
    await editor.execute('proposalsPanel', null);
    await waitFor(() => expect(editor.view.getByTestId('xlsx-proposal-stale').textContent).toContain('E7'));
    expect(editor.view.getByTestId('xlsx-proposal').textContent).toContain('Audit agent');
    expect(workbook.listProposals()[0]?.forceBlocked).toBe(true);
    expect(editor.view.queryByTestId('xlsx-proposal-force')).toBeNull();
    expect(editor.view.getByTestId('xlsx-proposal-force-blocked').textContent).toBe(
      'This proposal cannot be applied after a structural edit.'
    );
    await act(async () => {
      workbook.undo();
      editor.api().refreshProposals();
    });
    await waitFor(() => expect(editor.view.queryByTestId('xlsx-proposal-stale')).toBeNull());
    expect(workbook.listProposals()[0]?.forceBlocked).not.toBe(true);
    expect(editor.view.queryByTestId('xlsx-proposal-force-blocked')).toBeNull();
    expect(await editor.execute('proposalAccept', { proposalId: id })).toEqual({ ok: true, status: 'executed' });
    expect(workbook.cell(0, 6, 4).input).toBe('42');
  });

  it('hides force for an unrewritable formula even when another proposed cell only drifted', async () => {
    const editor = await mountCommands();
    const workbook = editor.api().handle;
    let id = '';
    await act(async () => {
      id = workbook.propose('Audit agent', null, [
        { sheet: 0, row: 6, col: 4, input: '=SUM(Table1[Amount])' },
        { sheet: 0, row: 9, col: 4, input: '42' },
      ]).id;
      workbook.editCell(0, 9, 4, '99');
      workbook.applyOps([{ type: 'insertRows', sheet: 0, at: 0, count: 1 }]);
      editor.api().refreshProposals();
    });
    await editor.execute('proposalsPanel', null);
    await waitFor(() => expect(editor.view.getByTestId('xlsx-proposal-stale').textContent).toContain('E8'));
    expect(workbook.listProposals()[0]?.forceBlocked).toBe(true);
    expect(editor.view.queryByTestId('xlsx-proposal-force')).toBeNull();
    expect(editor.view.getByTestId('xlsx-proposal-force-blocked').textContent).toBe(
      'This proposal cannot be applied after a structural edit.'
    );
    expect(failure(await editor.execute('proposalAccept', { proposalId: id, force: true }))).toBe(
      'proposal-stale'
    );
    expect(workbook.listProposals().map((proposal) => proposal.id)).toContain(id);
    expect(workbook.cell(0, 10, 4).input).toBe('99');
  });

  it('places host chrome by the toolbar and showToolbar props', async () => {
    const host = (
      <EditorToolbar mode="commands">
        <EditorToolbar.Toolbar>
          <ToolbarCommandButton id="undo" />
        </EditorToolbar.Toolbar>
        <EditorToolbar.FormulaBar />
      </EditorToolbar>
    );
    const editor = await mountCommands({ toolbar: host, readOnly: true });
    expect(editor.view.getByTestId('xlsx-toolbar')).toBeDefined();
    expect(editor.view.getByTestId('xlsx-formula-input')).toBeDefined();
    expect(editor.view.queryByTestId('xlsx-save')).toBeNull();
    await editor.execute('proposalsPanel', { open: true });
    const workspace = editor.view.getByTestId('xlsx-workspace');
    const panel = editor.view.getByTestId('xlsx-proposals-panel');
    expect(workspace.contains(panel)).toBe(true);
    expect(panel.style.top).toBe('4px');
    expect(
      editor.view.getByTestId('xlsx-toolbar').compareDocumentPosition(workspace) &
        Node.DOCUMENT_POSITION_FOLLOWING
    ).toBeTruthy();

    await act(async () => editor.rerender({ toolbar: null, readOnly: false }));
    expect(editor.view.queryByTestId('xlsx-toolbar')).toBeNull();
    expect(workspace.contains(editor.view.getByTestId('xlsx-proposals-panel'))).toBe(true);

    const bar = (
      <EditorToolbar mode="commands">
        <EditorToolbar.Toolbar>
          <ToolbarCommandButton id="bold" />
        </EditorToolbar.Toolbar>
      </EditorToolbar>
    );
    await act(async () => editor.rerender({ toolbar: bar, readOnly: false }));
    expect(editor.view.queryByTestId('xlsx-formula-input')).toBeNull();
    await act(async () => editor.rerender({ toolbar: bar, showToolbar: false, readOnly: false }));
    expect(editor.view.queryByTestId('xlsx-toolbar')).toBeNull();
    await act(async () => editor.rerender({ toolbar: undefined, readOnly: true }));
    expect(editor.view.queryByTestId('xlsx-toolbar')).toBeNull();
    await act(async () => editor.rerender({ toolbar: undefined, readOnly: false }));
    expect(editor.view.getByTestId('xlsx-save')).toBeDefined();
  });
});

describe('XlsxEditor edit batches', () => {
  async function mountApi(props: { readOnly?: boolean; onChange?: () => void } = {}) {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const file = plain.bytes.slice();
    const onReady = (ready: XlsxEditorApi) => {
      api = ready;
      mounted.onReady(ready);
    };
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={file} onReady={onReady} {...props} />);
    await mounted.ready();
    return { view, api: api!, file, onReady };
  }

  async function settled<T>(call: () => Promise<T>): Promise<T> {
    let value!: T;
    await act(async () => {
      value = await call();
    });
    return value;
  }

  const failed = (call: () => Promise<unknown>) =>
    settled(() => call().then(() => null, (error: unknown) => error));

  const setB3 = (expectVersion: string, value: string) => ({
    expectVersion,
    steps: [
      {
        op: 'setCellInputs' as const,
        target: { sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'B3' } },
        inputs: [[value]],
      },
    ],
  });

  function deferredClipboard() {
    let resolve!: (text: string) => void;
    const text = new Promise<string>((done) => {
      resolve = done;
    });
    const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { readText: () => text },
    });
    return {
      resolve,
      restore: () => {
        if (original) Object.defineProperty(navigator, 'clipboard', original);
        else Reflect.deleteProperty(navigator, 'clipboard');
      },
    };
  }

  it('commits drafts first, applies against the caller version and notifies once', async () => {
    let changes = 0;
    const { view, api } = await mountApi({ onChange: () => changes++ });
    const target = { row: 2, col: 1 };
    await act(async () => {
      api.selectCells(0, selectionAt(target));
    });
    fireEvent.doubleClick(view.getByTestId('xlsx-scroll'), pointAt(plain, target));
    fireEvent.change(await waitFor(() => view.getByTestId('xlsx-cell-editor')), {
      target: { value: '321' },
    });
    const beforeDraft = api.handle.version();

    const version = await settled(() => api.version());
    expect(api.handle.cell(0, 2, 1).input).toBe('321');
    expect(version).not.toBe(beforeDraft);
    expect(changes).toBe(1);

    const stale = await settled(() => api.applyEdits(setB3(beforeDraft, '999')));
    expect(stale.ok).toBe(false);
    if (!stale.ok) expect(stale.failure.code).toBe('stale-version');
    expect(changes).toBe(1);

    const result = await settled(() => api.applyEdits(setB3(version, '4242')));
    expect(result.ok && result.applied).toBe(true);
    expect(changes).toBe(2);
    await waitFor(() =>
      expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('4242')
    );
    const read = await settled(() =>
      api.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'D3' } }] })
    );
    expect(read.ok && read.ranges[0].cells[0][0].displayText).toBe('4299');
  });

  it('waits for a paste in flight before applying', async () => {
    const clipboard = deferredClipboard();
    try {
      const { view, api } = await mountApi();
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 2, col: 1 }));
      });
      const version = await settled(() => api.version());
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      const result = await settled(async () => {
        const pending = api.applyEdits(setB3(version, 'batch'));
        clipboard.resolve('pasted');
        return pending;
      });
      expect(result.ok).toBe(false);
      if (!result.ok) expect(result.failure.code).toBe('stale-version');
      expect(api.handle.cell(0, 2, 1).input).toBe('pasted');
    } finally {
      clipboard.restore();
    }
  });

  it('keeps an unsettled paste on the workbook it was accepted for', async () => {
    const clipboard = deferredClipboard();
    try {
      const { view, api } = await mountApi();
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 2, col: 1 }));
      });
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      const outcome = api.version().then(
        () => null,
        (error: unknown) => error
      );
      let current = api;
      const replacement = readySignal<XlsxEditorApi>(getConfig().asyncUtilTimeout);
      view.rerender(
        <XlsxEditor legacySyncApi experimentalWorkerOpen={false}
          file={plain.bytes.slice()}
          onReady={(ready) => {
            current = ready;
            replacement.onReady(ready);
          }}
        />
      );
      await replacement.ready();
      expect(current).not.toBe(api);
      const applied = await settled(() =>
        current.applyEdits(setB3(current.handle.version(), 'fresh'))
      );
      expect(applied).toMatchObject({ ok: true, applied: true });
      expect(current.handle.cell(0, 2, 1).input).toBe('fresh');
      expect(await settled(() => outcome)).toMatchObject({ code: 'document-replaced' });
    } finally {
      clipboard.restore();
    }
  });

  it('rejects when the workbook is replaced while input is flushing', async () => {
    const clipboard = deferredClipboard();
    try {
      const { view, api, onReady } = await mountApi();
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 2, col: 1 }));
      });
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      const outcome = api.applyEdits(setB3(api.handle.version(), 'batch')).then(
        () => null,
        (error: unknown) => error
      );
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()} onReady={onReady} />);
      await act(async () => clipboard.resolve('late'));
      const replaced = await settled(() => outcome);
      expect(replaced).toBeInstanceOf(XlsxCommandAdmissionError);
      expect(replaced).toMatchObject({
        name: 'XlsxCommandAdmissionError',
        code: 'document-replaced',
        message: 'The workbook was replaced',
      });
    } finally {
      clipboard.restore();
    }
  });

  it('lands a batch issued behind a queued paste after it and before later input', async () => {
    const clipboard = deferredClipboard();
    try {
      const { view, api } = await mountApi();
      const surface = view.getByTestId('xlsx-scroll');
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 2, col: 1 }));
      });
      const before = await settled(() => api.version());
      fireEvent.keyDown(surface, { key: 'v', ctrlKey: true });
      const pending = api.applyEdits(setB3(before, 'batch'));
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 3, col: 1 }));
      });
      fireEvent.keyDown(surface, { key: 'F2' });
      const cell = view.getByTestId('xlsx-cell-editor');
      fireEvent.change(cell, { target: { value: 'Later' } });
      fireEvent.keyDown(cell, { key: 'Enter' });
      expect(api.handle.cell(0, 3, 1).input).toBe('200');

      const result = await settled(async () => {
        clipboard.resolve('pasted');
        return pending;
      });
      expect(result.ok).toBe(false);
      if (!result.ok) {
        expect(result.failure.code).toBe('stale-version');
        expect([before, api.handle.version()]).not.toContain(result.version);
      }
      expect(api.handle.cell(0, 2, 1).input).toBe('pasted');
      expect(api.handle.cell(0, 3, 1).input).toBe('Later');
    } finally {
      clipboard.restore();
    }
  });

  it('fails reads and batches behind a refused entry with input-failed, as commands', async () => {
    const { view, api } = await mountApi();
    const target = { row: 2, col: 1 };
    await act(async () => {
      api.selectCells(0, selectionAt(target));
    });
    const version = await settled(() => api.version());
    fireEvent.doubleClick(view.getByTestId('xlsx-scroll'), pointAt(plain, target));
    const editor = await waitFor(() => view.getByTestId('xlsx-cell-editor'));
    fireEvent.change(editor, { target: { value: 'Refused' } });
    const editCell = api.handle.editCell;
    api.handle.editCell = () => {
      throw new Error('cell is locked');
    };
    try {
      fireEvent.keyDown(editor, { key: 'Enter' });
    } finally {
      api.handle.editCell = editCell;
    }

    const command = await settled(() => api.commands.execute('bold', null));
    expect(command.ok ? null : command.failure.code).toBe('input-failed');
    for (const call of [
      () => api.applyEdits(setB3(version, 'batch')),
      () => api.readCells({ ranges: [] }),
    ]) {
      const refused = await failed(call);
      expect(refused).toBeInstanceOf(XlsxCommandAdmissionError);
      expect((refused as XlsxCommandAdmissionError).code).toBe('input-failed');
    }
    expect(api.handle.cell(0, 2, 1).input).toBe('100');

    fireEvent.keyDown(view.getByTestId('xlsx-cell-editor'), { key: 'Enter' });
    expect(api.handle.cell(0, 2, 1).input).toBe('Refused');
    const current = await settled(() => api.version());
    const applied = await settled(() => api.applyEdits(setB3(current, 'batch')));
    expect(applied.ok && applied.applied).toBe(true);
  });

  function deferredClipboardWrite() {
    let settle!: () => void;
    const written = new Promise<void>((done) => {
      settle = done;
    });
    const original = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
    Object.defineProperty(navigator, 'clipboard', {
      configurable: true,
      value: { writeText: () => written },
    });
    return {
      settle,
      restore: () => {
        if (original) Object.defineProperty(navigator, 'clipboard', original);
        else Reflect.deleteProperty(navigator, 'clipboard');
      },
    };
  }

  it('clears the accepted cut target once the clipboard write settles', async () => {
    const clipboard = deferredClipboardWrite();
    try {
      const { view, api } = await mountApi();
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 2, col: 1 }));
      });
      const version = await settled(() => api.version());
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 3, col: 1 }));
      });
      const result = await settled(async () => {
        const pending = api.applyEdits(setB3(version, 'batch'));
        clipboard.settle();
        return pending;
      });
      expect(result.ok).toBe(false);
      if (!result.ok) expect(result.failure.code).toBe('stale-version');
      expect(api.handle.cell(0, 2, 1).input).toBe('');
      expect(api.handle.cell(0, 3, 1).input).toBe('200');
    } finally {
      clipboard.restore();
    }
  });

  it('drops a deferred cut when the workbook is replaced or turns read-only', async () => {
    for (const change of ['replace', 'readOnly'] as const) {
      const clipboard = deferredClipboardWrite();
      try {
        const { view, api, file, onReady } = await mountApi();
        await act(async () => {
          api.selectCells(0, selectionAt({ row: 2, col: 1 }));
        });
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
        let current = api;
        if (change === 'replace') {
          const replacement = readySignal<XlsxEditorApi>(getConfig().asyncUtilTimeout);
          const swap = (ready: XlsxEditorApi) => {
            current = ready;
            replacement.onReady(ready);
          };
          view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()} onReady={swap} />);
          await replacement.ready();
          expect(current).not.toBe(api);
        } else {
          view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={file} onReady={onReady} readOnly />);
        }
        await act(async () => clipboard.settle());
        expect(current.handle.cell(0, 2, 1).input).toBe('100');
      } finally {
        clipboard.restore();
        cleanup();
      }
    }
  });

  it('refuses a write when the editor turns read-only while input flushes', async () => {
    const clipboard = deferredClipboard();
    try {
      const { view, api, file, onReady } = await mountApi();
      await act(async () => {
        api.selectCells(0, selectionAt({ row: 2, col: 1 }));
      });
      const version = await settled(() => api.version());
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      const outcome = api.applyEdits(setB3(version, 'batch'));
      view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={file} onReady={onReady} readOnly />);
      await act(async () => clipboard.resolve('late'));
      const result = await settled(() => outcome);
      expect(result.ok).toBe(false);
      if (!result.ok) expect(result.failure.code).toBe('read-only');
      expect(api.handle.cell(0, 2, 1).input).toBe('100');
    } finally {
      clipboard.restore();
    }
  });

  it('refuses writes while read-only and ends a composition before a batch', async () => {
    const readOnly = await mountApi({ readOnly: true });
    const readVersion = await settled(() => readOnly.api.version());
    const refusals = [
      await settled(() => readOnly.api.validateEdits(setB3(readVersion, '1'))),
      await settled(() => readOnly.api.applyEdits(setB3(readVersion, '1'))),
    ];
    for (const refused of refusals) {
      expect(refused.ok).toBe(false);
      if (!refused.ok) expect(refused.failure.code).toBe('read-only');
    }
    const found = await settled(() => readOnly.api.findText({ text: 'Quarterly' }));
    expect(found.ok).toBe(true);
    cleanup();

    const { view, api } = await mountApi();
    const target = { row: 2, col: 1 };
    await act(async () => {
      api.selectCells(0, selectionAt(target));
    });
    fireEvent.doubleClick(view.getByTestId('xlsx-scroll'), pointAt(plain, target));
    const editor = await waitFor(() => view.getByTestId('xlsx-cell-editor'));
    act(() => editor.focus());
    fireEvent.compositionStart(editor);
    fireEvent.change(editor, { target: { value: '5' } });
    const before = api.handle.version();
    let waited = true;
    let composing!: Promise<XlsxEditResult>;
    await act(async () => {
      composing = api.applyEdits(setB3(before, '1'));
      void composing.then(() => (waited = false));
      await new Promise((resolve) => setTimeout(resolve, 0));
    });
    expect(waited).toBe(true);
    expect(api.handle.cell(0, 2, 1).input).toBe('100');
    fireEvent.change(editor, { target: { value: '55' } });
    const composed = await settled(async () => {
      fireEvent.compositionEnd(editor);
      return composing;
    });
    expect(composed.ok).toBe(false);
    if (!composed.ok) expect(composed.failure.code).toBe('stale-version');
    expect(api.handle.cell(0, 2, 1).input).toBe('55');
    const version = await settled(() => api.version());
    const validated = await settled(() => api.validateEdits(setB3(version, '66')));
    expect(validated.ok && validated.wouldApply).toBe(true);
  });
});

describe('XlsxEditor host controls', () => {
  it('returns the saved bytes from the sync save() under legacySyncApi alone', async () => {
    const worker = Object.getOwnPropertyDescriptor(globalThis, 'Worker');
    Object.defineProperty(globalThis, 'Worker', { configurable: true, writable: true, value: class {} });
    const workerOpen = spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(() => {
      throw new Error('opened the worker editor');
    });
    try {
      let api: XlsxEditorApi | undefined;
      const mounted = readySignal<XlsxEditorApi>();
      render(<XlsxEditor legacySyncApi file={plain.bytes.slice()} onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
      await mounted.ready();
      expect(workerOpen).not.toHaveBeenCalled();
      expect(api!.save().byteLength).toBeGreaterThan(0);
    } finally {
      workerOpen.mockRestore();
      if (worker) Object.defineProperty(globalThis, 'Worker', worker);
      else Reflect.deleteProperty(globalThis, 'Worker');
    }
  });

  it('lets a host flush and serialize inside the save callback without re-entering it', async () => {
    let api!: XlsxEditorApi;
    const mounted = readySignal<XlsxEditorApi>();
    let requests = 0;
    let saved!: Uint8Array;
    const builtIn: Uint8Array[] = [];
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
      onReady={(ready) => { api = ready; mounted.onReady(ready); }}
      onSave={(bytes) => builtIn.push(bytes)} onSaveRequest={async () => {
        requests++;
        await api.flushPendingInput();
        saved = api.save();
      }} />);
    await mounted.ready();
    fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: 'Host-owned save' } });
    let result!: XlsxCommandResult;
    await act(async () => { result = await api.commands.execute('save', null); });
    expect(result).toEqual({ ok: true, status: 'noop' });
    expect(requests).toBe(1);
    expect(builtIn).toHaveLength(0);
    const reopened = openWorkbook(saved);
    try { expect(reopened.cell(0, 0, 0).input).toBe('Host-owned save'); } finally { reopened.dispose(); }
  });

  it.each([
    ['in a worker', undefined, 'join', "Couldn't join the shared workbook"],
    ['in the page', false, 'join', "Couldn't join the shared workbook"],
    ['in a worker', undefined, 'open', "Couldn't open this workbook"],
    ['in the page', false, 'open', "Couldn't open this workbook"],
  ] as const)('blames the file only when the file does not open (%s, %p, %s)', async (_where, worker, failure, title) => {
    const onError = mock((_error: Error) => {});
    const file = failure === 'open' ? Uint8Array.of(1, 2, 3) : plain.bytes.slice();
    const view = render(<XlsxEditor experimentalWorkerOpen={worker} file={file} onError={onError}
      collaboration={{ clientId: 4301, initialUpdate: Uint8Array.of(7) }} />);
    await waitFor(() => expect(onError).toHaveBeenCalled(), MOUNTED);
    const shown = await view.findByTestId('xlsx-error');
    expect(shown.getAttribute('data-failure')).toBe(failure);
    expect(shown.textContent).toContain(title);
    expect(shown.textContent!.includes('The file may be damaged')).toBe(failure === 'open');
  });

  it('closes the in-thread workbook when onReady throws', async () => {
    const failure = new Error('Host ready failed');
    const onError = mock((_error: Error) => {});
    const view = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes.slice()}
      onReady={() => { throw failure; }} onError={onError} />);
    await waitFor(() => expect(onError).toHaveBeenCalledTimes(1), MOUNTED);
    expect(onError.mock.calls[0]).toHaveLength(1);
    expect(onError.mock.calls[0]![0]).toBe(failure);
    expect(view.getByTestId('xlsx-error').getAttribute('data-failure')).toBe('open');
  });

  it.each([true, false])('allows another save after the host callback rejects (legacySyncApi: %p)', async (legacy) => {
    const mounted = readySignal<XlsxEditorApi | XlsxAsyncEditorApi>();
    let requests = 0;
    const saved: Uint8Array[] = [];
    const failure = new Error('Host save failed');
    const onError = mock((_error: Error, _info?: { recoverable: boolean }) => {});
    const props = { file: plain.bytes.slice(), onReady: mounted.onReady, onError,
      onSave: (bytes: Uint8Array) => saved.push(bytes), onSaveRequest: async () => {
        if (++requests === 1) throw failure;
        return true;
      } };
    const view = render(legacy ? <XlsxEditor legacySyncApi experimentalWorkerOpen={false} {...props} />
      : <XlsxEditor experimentalWorkerOpen={false} {...props} />);
    const api = await mounted.ready();
    await act(async () => {
      const failed = await api.commands.execute('save', null);
      expect(failed).toMatchObject({ ok: false, failure: { code: 'command-failed' } });
    });
    expect(view.getByTestId('xlsx-input-refusal').textContent)
      .toBe('The workbook could not be saved. Your changes are still here.');
    expect(view.queryByTestId('xlsx-error')).toBeNull();
    expect(onError).toHaveBeenCalledTimes(1);
    expect(onError.mock.calls[0]).toHaveLength(legacy ? 1 : 2);
    expect(onError.mock.calls[0]).toEqual(legacy ? [failure] : [failure, { recoverable: true }]);
    await act(async () => {
      expect(await api.commands.execute('save', null)).toEqual({ ok: true, status: 'executed' });
    });
    expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
    expect(saved).toHaveLength(1);
    expect(requests).toBe(2);
  });

  for (const decision of [true, false, undefined] as const) {
    it(`awaits one save request returning ${String(decision)} before exporting`, async () => {
      const mounted = readySignal<XlsxEditorApi>();
      let requests = 0;
      let release!: (value: boolean | void) => void;
      const pending = new Promise<boolean | void>((resolve) => { release = resolve; });
      const saved: Uint8Array[] = [];
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
        onReady={mounted.onReady}
        onSaveRequest={() => { requests++; return pending; }} onSave={(bytes) => saved.push(bytes)} />);
      await mounted.ready();
      fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: 'Host save draft' } });
      fireEvent.keyDown(view.getByTestId('xlsx-formula-input'), { key: 's', ctrlKey: true });
      fireEvent.keyDown(view.getByTestId('xlsx-formula-input'), { key: 's', ctrlKey: true });
      await waitFor(() => expect(requests).toBe(1));
      expect(saved).toHaveLength(0);
      await act(async () => { release(decision); });
      expect(saved).toHaveLength(decision === true ? 1 : 0);
      if (decision === true) {
        const reopened = openWorkbook(saved[0]);
        try { expect(reopened.cell(0, 0, 0).input).toBe('Host save draft'); } finally { reopened.dispose(); }
      }
    });
  }

  for (const source of ['cell', 'formula'] as const) {
    it(`waits for ${source} composition before making the draft authoritative`, async () => {
      let api: XlsxEditorApi | undefined;
      const mounted = readySignal<XlsxEditorApi>();
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
        onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
      await mounted.ready();
      const target = { row: 2, col: 0 };
      await act(async () => { api!.selectCells(0, selectionAt(target)); });
      if (source === 'cell') fireEvent.doubleClick(view.getByTestId('xlsx-scroll'), pointAt(plain, target));
      const input = view.getByTestId(source === 'cell' ? 'xlsx-cell-editor' : 'xlsx-formula-input');
      fireEvent.compositionStart(input);
      fireEvent.change(input, { target: { value: '日本' } });
      let finished = false;
      const flushed = api!.flushPendingInput().then(() => { finished = true; });
      await Promise.resolve();
      expect(finished).toBe(false);
      expect(() => api!.save()).toThrow(XlsxSaveRefusedError);
      fireEvent.keyDown(input, { key: 'Enter', isComposing: true });
      expect(api!.handle.cell(0, target.row, target.col).input).toBe('Line item 1');
      fireEvent.change(input, { target: { value: '日本語' } });
      await act(async () => { fireEvent.compositionEnd(input, { data: '日本語' }); await flushed; });
      expect(api!.handle.cell(0, target.row, target.col).input).toBe('日本語');
      let bytes!: Uint8Array;
      await act(async () => { bytes = api!.save(); });
      const reopened = openWorkbook(bytes);
      try { expect(reopened.cell(0, target.row, target.col).input).toBe('日本語'); } finally { reopened.dispose(); }
    });
  }

  it('flushes an accepted asynchronous paste', async () => {
    let api: XlsxEditorApi | undefined;
    let release!: (value: string) => void;
    const clipboard = navigator.clipboard.readText;
    navigator.clipboard.readText = () => new Promise<string>((resolve) => { release = resolve; });
    try {
      const mounted = readySignal<XlsxEditorApi>();
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
        onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
      await mounted.ready();
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
      let finished = false;
      const flushed = api!.flushPendingInput().then(() => { finished = true; });
      await Promise.resolve();
      expect(finished).toBe(false);
      await act(async () => { release('Pasted\tPair'); await flushed; });
      expect(api!.handle.cell(0, 0, 0).input).toBe('Pasted');
      expect(api!.handle.cell(0, 0, 1).input).toBe('Pair');
    } finally { navigator.clipboard.readText = clipboard; }
  });

  it('rejects stale flushes and discards a save waiting on the replaced workbook', async () => {
    const opened: XlsxEditorApi[] = [];
    const mounted = readySignal<XlsxEditorApi>();
    let requests = 0;
    let release!: (value: boolean) => void;
    const pending = new Promise<boolean>((resolve) => { release = resolve; });
    const saved: Uint8Array[] = [];
    const props = { onReady: (ready: XlsxEditorApi) => { opened.push(ready); mounted.onReady(ready); },
      onSaveRequest: () => { requests++; return pending; }, onSave: (bytes: Uint8Array) => { saved.push(bytes); } };
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} {...props} file={plain.bytes.slice()} />);
    await mounted.ready();
    expect(opened).toHaveLength(1);
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 's', ctrlKey: true });
    await waitFor(() => expect(requests).toBe(1));
    fireEvent.compositionStart(view.getByTestId('xlsx-formula-input'));
    const flushed = opened[0].flushPendingInput();
    void flushed.catch(() => {});
    await act(async () => { view.rerender(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} {...props} file={plain.bytes.slice()} />); });
    await expect(flushed).rejects.toThrow(XlsxCommandAdmissionError);
    await mounted.ready(2, getConfig().asyncUtilTimeout);
    expect(opened).toHaveLength(2);
    await act(async () => { release(true); });
    expect(saved).toHaveLength(0);
    expect(() => opened[0].save()).toThrow(XlsxCommandAdmissionError);
    expect(opened[0].getPositionAtPoint(1, 1)).toBeNull();
  });

  it('queries painted cells without moving selection and returns null over charts', async () => {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={charted.bytes.slice()}
      onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
    await mounted.ready();
    const canvas = view.container.querySelector('canvas')!;
    canvas.getBoundingClientRect = () => new DOMRect(40, 60, VIEWPORT.width, VIEWPORT.height);
    const surface = view.getByTestId('xlsx-scroll');
    const live = api!.handle.displayList({ x: surface.scrollLeft, y: surface.scrollTop, ...VIEWPORT });
    const target = cellRect(live.grid!, 3, 0)!;
    const point = { clientX: target.x + target.w / 2, clientY: target.y + target.h / 2 };
    await waitFor(() => expect(api!.getPositionAtPoint(40 + point.clientX, 60 + point.clientY)).toEqual({ sheet: 0, row: 3, col: 0 }));
    for (const scale of [0.75, 1.5]) {
      canvas.getBoundingClientRect = () => new DOMRect(40, 60, VIEWPORT.width * scale, VIEWPORT.height * scale);
      expect(api!.getPositionAtPoint(40 + point.clientX * scale, 60 + point.clientY * scale)).toEqual({ sheet: 0, row: 3, col: 0 });
    }
    canvas.getBoundingClientRect = () => new DOMRect(40, 60, VIEWPORT.width, VIEWPORT.height);
    const name = (view.getByTestId('xlsx-name-box') as HTMLInputElement).value;
    const focused = document.activeElement;
    const chart = charted.charts![0];
    expect(api!.getPositionAtPoint(40 + chart.rect.x + chart.rect.w / 2, 60 + chart.rect.y + chart.rect.h / 2)).toBeNull();
    expect(api!.getPositionAtPoint(39, 70)).toBeNull();
    expect(api!.getPositionAtPoint(NaN, 70)).toBeNull();
    expect((view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe(name);
    expect(document.activeElement).toBe(focused);
  });
});

describe('clipboard access failure recovery', () => {
  for (const unavailable of [false, true]) {
    it(`keeps saving available when clipboard reads are ${unavailable ? 'unavailable' : 'denied'}`, async () => {
      const read = navigator.clipboard.readText;
      navigator.clipboard.readText = unavailable ? undefined as unknown as typeof read
        : () => Promise.reject(new Error('Clipboard access denied'));
      try {
        let api: XlsxEditorApi | undefined;
        const mounted = readySignal<XlsxEditorApi>();
        const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
          onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
        await mounted.ready();
        fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: 'Keep my edits' } });
        fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'v', ctrlKey: true });
        let bytes!: Uint8Array;
        await act(async () => { await api!.flushPendingInput(); bytes = api!.save(); });
        const reopened = openWorkbook(bytes);
        try { expect(reopened.cell(0, 0, 0).input).toBe('Keep my edits'); } finally { reopened.dispose(); }
      } finally { navigator.clipboard.readText = read; }
    });
  }

  it('keeps the original cell when a cut cannot write to the clipboard', async () => {
    const write = navigator.clipboard.writeText;
    navigator.clipboard.writeText = () => Promise.reject(new Error('Clipboard access denied'));
    try {
      let api: XlsxEditorApi | undefined;
      const mounted = readySignal<XlsxEditorApi>();
      const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={plain.bytes.slice()}
        onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
      await mounted.ready();
      const before = api!.handle.cell(0, 0, 0).input;
      fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'x', ctrlKey: true });
      await act(async () => { await api!.flushPendingInput(); });
      expect(api!.handle.cell(0, 0, 0).input).toBe(before);
    } finally { navigator.clipboard.writeText = write; }
  });
});

describe('XlsxEditor protected sheets', () => {
  const PROTECTED = 'This cell is on a protected sheet.';

  async function protectedBook(protectedSheet: boolean, formatCells: boolean) {
    const zip = new JSZip();
    zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
    zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
    zip.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>');
    zip.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    zip.file('xl/styles.xml', '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>');
    zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"><v>2</v></c></row></sheetData>${protectedSheet ? `<sheetProtection sheet="1"${formatCells ? ' formatCells="0"' : ''}/>` : ''}</worksheet>`);
    return zip.generateAsync({ type: 'uint8array' });
  }

  async function mountProtected({ protectedSheet = true, formatCells = false } = {}) {
    let api: XlsxEditorApi | undefined;
    const mounted = readySignal<XlsxEditorApi>();
    const saves: Uint8Array[] = [];
    const file = await protectedBook(protectedSheet, formatCells);
    const view = render(<XlsxEditor legacySyncApi experimentalWorkerOpen={false} file={file}
      onSave={(bytes) => { saves.push(bytes); }} onReady={(ready) => { api = ready; mounted.onReady(ready); }} />);
    await mounted.ready();
    const surface = view.getByTestId('xlsx-scroll');
    const select = (col: number, to = col) => act(async () => {
      api!.selectCells(0, { anchor: { row: 0, col }, focus: { row: 0, col: to } });
    });
    const type = async (value: string) => {
      fireEvent.keyDown(surface, { key: 'F2' });
      const editor = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
      fireEvent.change(editor, { target: { value } });
      fireEvent.keyDown(editor, { key: 'Enter' });
    };
    const execute = async <K extends XlsxCommandId>(id: K, args: XlsxCommandArgs[K]) => {
      let result!: XlsxCommandResult;
      await act(async () => { result = await api!.commands.execute(id, args); });
      return result;
    };
    const flush = () => act(async () => { await api!.flushPendingInput().catch(() => {}); });
    return {
      view, surface, saves, select, type, execute, flush,
      api: () => api!,
      input: (col: number) => api!.handle.cell(0, 0, col).input,
      refusal: () => view.queryByTestId('xlsx-input-refusal')?.textContent ?? null,
    };
  }

  for (const formatCells of [false, true]) {
    it(`refuses typing into a locked cell and keeps the draft open at its cell when formatCells=${formatCells}`, async () => {
      const book = await mountProtected({ formatCells });
      await book.select(0);
      const version = book.api().handle.version();
      await book.type('changed');
      await waitFor(() => expect(book.refusal()).toBe(PROTECTED));
      expect((book.view.getByTestId('xlsx-cell-editor') as HTMLInputElement).value).toBe('changed');
      expect((book.view.getByTestId('xlsx-name-box') as HTMLInputElement).value).toBe('A1');
      expect(book.input(0)).toBe('1');
      expect(book.api().handle.version()).toBe(version);
      expect(book.view.queryByTestId('xlsx-error')).toBeNull();
      expect(await book.execute('save', null)).toMatchObject({ ok: false, failure: { code: 'sheet-protected', message: PROTECTED } });
      expect(book.saves).toHaveLength(0);
      fireEvent.keyDown(book.view.getByTestId('xlsx-cell-editor'), { key: 'Escape' });
      expect(await book.execute('save', null)).toEqual({ ok: true, status: 'executed' });
      const saved = openWorkbook(book.saves[0]);
      try { expect(saved.cell(0, 0, 0).input).toBe('1'); } finally { saved.dispose(); }
    });
  }

  it('sends a typed edit to the engine without a protectedSheets opt-in, so it stays refused', async () => {
    const book = await mountProtected();
    const handle = book.api().handle;
    const editCell = handle.editCell;
    const calls: unknown[][] = [];
    handle.editCell = (...args: Parameters<typeof editCell>) => {
      calls.push(args);
      return editCell(...args);
    };
    try {
      await book.select(0);
      await book.type('changed');
      await waitFor(() => expect(book.refusal()).toBe(PROTECTED));
    } finally {
      handle.editCell = editCell;
    }
    expect(calls).toEqual([[0, 0, 0, 'changed']]);
    expect(book.input(0)).toBe('1');
  });

  it('writes an unlocked cell of a protected sheet', async () => {
    const book = await mountProtected();
    await book.select(1);
    await book.type('unlocked');
    await waitFor(() => expect(book.input(1)).toBe('unlocked'));
    expect(book.input(0)).toBe('1');
    expect(book.refusal()).toBeNull();
    expect(book.view.queryByTestId('xlsx-cell-editor')).toBeNull();
  });

  it('writes any cell of an unprotected sheet', async () => {
    const book = await mountProtected({ protectedSheet: false });
    await book.select(0);
    await book.type('unprotected');
    await waitFor(() => expect(book.input(0)).toBe('unprotected'));
    expect(book.refusal()).toBeNull();
  });

  it('refuses a formula bar commit into a locked cell', async () => {
    const book = await mountProtected();
    await book.select(0);
    const formula = book.view.getByTestId('xlsx-formula-input') as HTMLInputElement;
    fireEvent.change(formula, { target: { value: '=B1*2' } });
    fireEvent.keyDown(formula, { key: 'Enter' });
    await waitFor(() => expect(book.refusal()).toBe(PROTECTED));
    expect(book.input(0)).toBe('1');
    expect(await book.execute('bold', null)).toMatchObject({ ok: false, failure: { code: 'sheet-protected' } });
  });

  it('refuses Delete on a locked cell and clears an unlocked one', async () => {
    const book = await mountProtected();
    await book.select(0, 1);
    fireEvent.keyDown(book.surface, { key: 'Delete' });
    await book.flush();
    await waitFor(() => expect(book.refusal()).toBe(PROTECTED));
    expect([book.input(0), book.input(1)]).toEqual(['1', '2']);
    await book.select(1);
    fireEvent.keyDown(book.surface, { key: 'Delete' });
    await book.flush();
    expect([book.input(0), book.input(1)]).toEqual(['1', '']);
    expect(book.refusal()).toBeNull();
  });

  it('refuses a paste that reaches a locked cell and a cut of one', async () => {
    const clipboard = navigator.clipboard;
    const { read, readText, writeText } = clipboard;
    let text = 'p\tq';
    const written: string[] = [];
    clipboard.read = undefined as unknown as typeof read;
    clipboard.readText = () => Promise.resolve(text);
    clipboard.writeText = (value: string) => { written.push(value); return Promise.resolve(); };
    try {
      const book = await mountProtected();
      await book.select(1);
      fireEvent.keyDown(book.surface, { key: 'v', ctrlKey: true });
      await book.flush();
      await waitFor(() => expect(book.refusal()).toBe(PROTECTED));
      expect([book.input(1), book.api().handle.cell(0, 0, 2).input]).toEqual(['2', '']);
      text = 'p';
      fireEvent.keyDown(book.surface, { key: 'v', ctrlKey: true });
      await book.flush();
      await waitFor(() => expect(book.input(1)).toBe('p'));
      await book.select(0);
      fireEvent.keyDown(book.surface, { key: 'x', ctrlKey: true });
      await book.flush();
      await waitFor(() => expect(book.refusal()).toBe(PROTECTED));
      expect(written).toEqual(['1']);
      expect(book.input(0)).toBe('1');
    } finally {
      clipboard.read = read;
      clipboard.readText = readText;
      clipboard.writeText = writeText;
    }
  });

  it('refuses formatting a protected sheet that does not allow formatting cells', async () => {
    const book = await mountProtected();
    await book.select(1);
    expect(await book.execute('bold', null)).toMatchObject({ ok: false, failure: { code: 'sheet-protected', message: PROTECTED } });
    expect(book.api().handle.selectionFormatting(0, 'B1:B1').bold).toBe(false);
    await waitFor(() => expect(book.refusal()).toBe(PROTECTED));
    expect(book.view.queryByTestId('xlsx-error')).toBeNull();
  });

  it('formats cells of a protected sheet that allows it and refuses merging them', async () => {
    const book = await mountProtected({ formatCells: true });
    await book.select(1);
    expect(await book.execute('bold', null)).toEqual({ ok: true, status: 'executed' });
    expect(book.api().handle.selectionFormatting(0, 'B1:B1').bold).toBe(true);
    await book.select(0, 1);
    expect(await book.execute('merge', { value: 'all' })).toMatchObject({ ok: false, failure: { code: 'sheet-protected', message: PROTECTED } });
    expect(book.api().handle.mergedRanges(0, 'A1:B1')).toHaveLength(0);
    expect(book.input(1)).toBe('2');
  });
});

async function layoutTestWorkbook(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await hostProposalWorkbook());
  const open = '<mergeCells count="1"><mergeCell ref="F1:G1"/></mergeCells>';
  for (const [sheet, features] of [[1, open], [2, '<sheetProtection sheet="1"/>']] as const) {
    const path = `xl/worksheets/sheet${sheet}.xml`;
    const xml = await zip.file(path)!.async('string');
    zip.file(path, xml.replace('</worksheet>', `${features}</worksheet>`));
  }
  return zip.generateAsync({ type: 'uint8array' });
}

const validationSheetPart = 'xl/worksheets/sheet2.xml';

function encodeCheckpointLength(length: number): number[] {
  const prefix: number[] = [];
  while (length >= 128) {
    prefix.push((length & 127) | 128);
    length >>>= 7;
  }
  prefix.push(length);
  return prefix;
}

async function validationWarningCheckpoint(file: Uint8Array, name: string, formula: string): Promise<Uint8Array> {
  const handle = workbookLoader.openWorkbook(file);
  let checkpoint: Uint8Array;
  try {
    handle.applyOps([{ type: 'renameSheet', sheet: 0, name }]);
    expect(handle.sheetInfo().sheetNames[0]).toBe(name);
    checkpoint = workbookLoader.workbookRecoveryCheckpoint(handle, 0);
  } finally { handle.dispose(); }

  const zip = await JSZip.loadAsync(file);
  const sheet = await zip.file(validationSheetPart)!.async('string');
  const validation = `<dataValidations count="1"><dataValidation type="list" sqref="B1"><formula1>${formula}</formula1></dataValidation></dataValidations>`;
  zip.file(validationSheetPart, sheet.replace('</worksheet>', `${validation}</worksheet>`));
  const source = await zip.generateAsync({ type: 'uint8array' });

  const sourceOffset = checkpoint.length - file.length - 1;
  const originalLength = encodeCheckpointLength(file.length);
  const lengthOffset = sourceOffset - originalLength.length;
  expect(checkpoint.subarray(lengthOffset - 1, sourceOffset)).toEqual(new Uint8Array([1, ...originalLength]));
  expect(checkpoint.subarray(sourceOffset, -1)).toEqual(file);
  expect(checkpoint[checkpoint.length - 1]).toBe(0);

  const newLength = encodeCheckpointLength(source.length);
  const restored = new Uint8Array(lengthOffset + newLength.length + source.length + 1);
  restored.set(checkpoint.subarray(0, lengthOffset));
  restored.set(newLength, lengthOffset);
  restored.set(source, lengthOffset + newLength.length);
  const digestOffset = 9;
  const payloadOffset = digestOffset + 32;
  restored.set(createHash('sha256').update(restored.subarray(payloadOffset)).digest(), digestOffset);
  return restored;
}

describe('async editor host props', () => {
  for (const [code, name, formula] of [
    [null, '', ''],
    ['unrewritable-formula', 'New Data', 'Data!A1<x/>'],
    ['unwritable-reference', 'D\u0001', 'Data!$A$1:$A$5'],
  ] as const) {
    it(`matches legacy saves on both editor routes ${code ? `with ${code}` : 'without warnings'}`, async () => {
      const file = await hostProposalWorkbook([{ name: 'Data' }, { name: 'Other' }]);
      const checkpoint = code ? await validationWarningCheckpoint(file, name, formula) : null;
      const legacy = checkpoint ? workbookLoader.openWorkbookRecoveryCheckpoint(checkpoint, 0)
        : workbookLoader.openWorkbook(file);
      let expected: SaveResult;
      try { expected = legacy.saveWithWarnings(); }
      finally { legacy.dispose(); }
      expect(expected.warnings).toEqual(code ? [expect.objectContaining({
        code, part: validationSheetPart, element: 'data-validation', sheet: 'Other',
      })] : []);

      const opening = checkpoint ? spyOn(workbookLoader, 'openWorkbook').mockImplementation((_bytes, options) =>
        workbookLoader.openWorkbookRecoveryCheckpoint(checkpoint, 0, options)) : null;
      try {
        const saveCalls: string[] = [];
        const open = spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
          createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), (transport) => ({
            ...transport,
            listen: (listener) => transport.listen((message) => {
              if (isClientMessage(message) && message.kind === 'call' &&
                (message.method === 'save' || message.method === 'saveWithWarnings')) saveCalls.push(message.method);
              listener(message);
            }),
          }), options));
        try {
          for (const worker of [false, true]) {
            let api!: XlsxAsyncEditorApi;
            const mounted = readySignal<XlsxAsyncEditorApi>();
            const onSave = mock((_bytes: Uint8Array) => {});
            const props = { file, showToolbar: false, defaultFonts: false, onSave,
              onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); } };
            const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
              : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
            try {
              await mounted.ready();
              await act(async () => {
                const detailedSave: Promise<SaveResult> = api.save({ warnings: true });
                const detailed = await detailedSave;
                expect(detailed).toEqual(expected);
                expect(onSave).toHaveBeenCalledTimes(1);
                expect(onSave.mock.calls[0]![0]).toBe(detailed.bytes);
                expect(saveCalls).toEqual(worker ? ['saveWithWarnings'] : []);
                onSave.mockClear();
                const plainSave: Promise<Uint8Array> = api.save();
                const plain = await plainSave;
                expect(plain).toEqual(detailed.bytes);
                expect(onSave).toHaveBeenCalledTimes(1);
                expect(onSave.mock.calls[0]![0]).toBe(plain);
                expect(saveCalls).toEqual(worker ? ['saveWithWarnings', 'saveWithWarnings'] : []);
              });
            } finally { view.unmount(); }
          }
        } finally { open.mockRestore(); }
      } finally { opening?.mockRestore(); }
    }, 20_000);
  }
});

async function mediaTestWorkbook(
  pictures = [
    { name: '\uFFFD.png', extension: 'png', mime: 'image/png', bytes: Uint8Array.of(0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a) },
    { name: 'image2.jpg', extension: 'jpg', mime: 'image/jpeg', bytes: Uint8Array.of(0xff, 0xd8, 0xff, 0xd9) },
    { name: 'image3.wmf', extension: 'wmf', mime: 'image/x-wmf', bytes: Uint8Array.of(0xd7, 0xcd, 0xc6, 0x9a) },
  ],
) {
  const zip = await JSZip.loadAsync(await hostProposalWorkbook([{ name: 'Pictures' }]));
  const officeRels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const relationships = (links: string) =>
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${links}</Relationships>`;
  const drawingPath = 'xl/drawings/drawing1.xml';
  const sheetPath = 'xl/worksheets/sheet1.xml';
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace('</Types>', pictures.map(({ extension, mime }) =>
    `<Default Extension="${extension}" ContentType="${mime}"/>`).join('') +
    `<Override PartName="/${drawingPath}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`));
  const sheet = await zip.file(sheetPath)!.async('string');
  zip.file(sheetPath, sheet.replace('</worksheet>', `<drawing xmlns:r="${officeRels}" r:id="rIdDrawing"/></worksheet>`));
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', relationships(
    `<Relationship Id="rIdDrawing" Type="${officeRels}/drawing" Target="../drawings/drawing1.xml"/>`));
  const media = pictures.map(({ name, bytes }, index) => {
    const path = `xl/media/${name}`;
    zip.file(path, bytes);
    return { name, path, bytes, id: index + 1 };
  });
  zip.file('xl/drawings/_rels/drawing1.xml.rels', relationships(media.map(({ name, id }) =>
    `<Relationship Id="rId${id}" Type="${officeRels}/image" Target="../media/${name}"/>`).join('')));
  const anchors = media.map(({ name, id }) => `<xdr:oneCellAnchor>
    <xdr:from><xdr:col>${id}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
    <xdr:ext cx="95250" cy="95250"/>
    <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="${name}"/><xdr:cNvPicPr/></xdr:nvPicPr>
      <xdr:blipFill><a:blip r:embed="rId${id}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr/>
    </xdr:pic><xdr:clientData/>
  </xdr:oneCellAnchor>`).join('');
  zip.file(drawingPath, `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${officeRels}">${anchors}</xdr:wsDr>`);
  return { file: await zip.generateAsync({ type: 'uint8array' }), media };
}

describe('async editor host props', () => {
  it('reads the original PNG, JPEG and WMF bytes through both async routes', async () => {
    const { file, media } = await mediaTestWorkbook();
    const missing = 'xl/media/missing.png';
    const legacy = openWorkbook(file);
    try {
      expect(() => legacy.mediaBytes(missing)).toThrow(`no picture draws ${missing}`);
      for (const worker of [false, true]) {
        const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
          createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
        let api!: XlsxAsyncEditorApi;
        const mounted = readySignal<XlsxAsyncEditorApi>();
        const props = { file: file.slice(), showToolbar: false, defaultFonts: false,
          onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); } };
        const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
        try {
          await mounted.ready();
          for (const { path, bytes } of media) {
            const expected = legacy.mediaBytes(path);
            expect(expected).toEqual(bytes);
            expect(await api.mediaBytes(path)).toEqual(expected);
          }
          expect(await api.mediaBytes(missing)).toBeUndefined();
          expect(await api.mediaBytes('xl/media/missing\uD800.png')).toBeUndefined();
          expect(await api.mediaBytes('xl/media/\uD800.png')).toBeUndefined();
        } finally {
          view.unmount();
          open?.mockRestore();
        }
      }
    } finally {
      legacy.dispose();
    }
  }, 30_000);

  for (const worker of [false, true]) {
    const route = worker ? 'worker' : 'in-thread';

    it(`matches a clockless batch after clearing the context to one with no context ever set on the ${route} editor`, async () => {
      const file = await hostProposalWorkbook([{ name: 'Data' }]);
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      const serial = 47_000.25;
      const run = async (clear: boolean) => {
        let api!: XlsxAsyncEditorApi;
        const props = { file: file.slice(), defaultFonts: false, onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
        const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
        const target = { sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'A1' } };
        try {
          await waitFor(() => expect(api).toBeDefined(), MOUNTED);
          const now = spyOn(Date, 'now').mockReturnValue((47_000 - 25_569) * 86_400_000);
          const timezone = spyOn(Date.prototype, 'getTimezoneOffset').mockReturnValue(0);
          try {
            await act(async () => {
              if (clear) {
                await api.setCalculationContext({ nowSerial: 45_000.75, randSeed: 42 });
                await api.setCalculationContext(null);
              }
              now.mockReturnValue((serial - 25_569) * 86_400_000);
              expect(await api.applyEdits({ expectVersion: await api.version(),
                steps: [{ op: 'setCellInputs', target, inputs: [['=NOW()']] }],
              })).toMatchObject({ ok: true, applied: true });
            });
            const result = await api.readCells({ ranges: [target] });
            if (!result.ok) throw new Error(result.failure.message);
            return { value: result.ranges[0].cells[0][0].value, status: await api.calculationStatus() };
          } finally {
            timezone.mockRestore();
            now.mockRestore();
          }
        } finally {
          view.unmount();
        }
      };
      try {
        const baseline = await run(false);
        if (worker) expect(baseline.value).toEqual({ kind: 'number', value: serial });
        else expect(baseline.status.unevaluatedCells).toContainEqual(expect.objectContaining({ address: 'A1' }));
        expect(await run(true)).toEqual(baseline);
      } finally { open?.mockRestore(); }
    }, 20_000);

    it(`orders the first pin and clear before immediate typing on the ${route} editor`, async () => {
      const file = await hostProposalWorkbook([{ name: 'Data' }]);
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      let api!: XlsxAsyncEditorApi;
      const props = { file, defaultFonts: false, onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await waitFor(() => expect(api).toBeDefined(), MOUNTED);
        const formula = view.getByTestId('xlsx-formula-input');
        const request = { ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'A1' } }] };
        await act(async () => {
          const pinned = { nowSerial: 45_000.75, randSeed: 42 };
          const setting = api.setCalculationContext(pinned);
          fireEvent.change(formula, { target: { value: '=NOW()' } });
          const first = api.readCells({ ...request, include: ['input'] });
          await setting;
          expect(await first).toMatchObject({
            ok: true, ranges: [{ cells: [[{ input: '=NOW()', value: { kind: 'number', value: pinned.nowSerial } }]] }],
          });
          const serial = 47_000.25;
          const clock = spyOn(Date, 'now').mockReturnValue((serial - 25_569) * 86_400_000);
          const timezone = spyOn(Date.prototype, 'getTimezoneOffset').mockReturnValue(0);
          try {
            const clearing = api.setCalculationContext(null);
            fireEvent.change(formula, { target: { value: '=NOW()+1' } });
            const after = api.readCells({ ...request, include: ['input'] });
            await clearing;
            expect(await after).toMatchObject({
              ok: true, ranges: [{ cells: [[{ input: '=NOW()+1', value: { kind: 'number', value: serial + 1 } }]] }],
            });
          } finally {
            timezone.mockRestore();
            clock.mockRestore();
          }
        });
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }, 20_000);

    it(`orders calculation controls with batches and history on the ${route} editor`, async () => {
      const file = await hostProposalWorkbook([{ name: 'Data' }]);
      const calls: string[] = [];
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), (transport) => ({
          ...transport,
          listen: (listener) => transport.listen((message) => {
            if (isClientMessage(message) && message.kind === 'call') calls.push(message.method);
            listener(message);
          }),
        }), options)) : null;
      const legacy = openWorkbook(file);
      let api!: XlsxAsyncEditorApi;
      const changed = mock(() => {});
      const props = { file, defaultFonts: false, onChange: changed,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await waitFor(() => expect(api).toBeDefined(), MOUNTED);
        const query = (a1: string) => ({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1' as const, a1 } }] });
        const values = (result: xlsx.XlsxReadResult) => {
          if (!result.ok) throw new Error(result.failure.message);
          return result.ranges[0].cells[0].map((cell) => cell.value);
        };
        const formulas = ['=NOW()', '=TODAY()', '=RAND()', '=RANDBETWEEN(1,1000000)'];
        const first = { nowSerial: 45_000.75, randSeed: 42 };
        const next = { nowSerial: 46_000.25, randSeed: 73 };
        const batch = (a1: string, inputs: string[], expectVersion: string): XlsxEditRequest => ({
          expectVersion, steps: [{ op: 'setCellInputs', target: query(a1).ranges[0], inputs: [inputs] }],
        });
        await act(async () => {
          expect(await api.calculationStatus()).toEqual(legacy.calculationStatus());
          const version = await api.version();
          const context = { ...first };
          const pin = api.setCalculationContext(context);
          context.nowSerial = next.nowSerial;
          context.randSeed = next.randSeed;
          const applying = api.applyEdits(batch('A6:D6', formulas, version));
          legacy.setCalculationContext(first);
          expect(legacy.applyEdits(batch('A6:D6', formulas, legacy.version())))
            .toMatchObject({ ok: true, applied: true });
          await pin;
          expect(await applying).toMatchObject({ ok: true, applied: true });
          expect(await api.calculationStatus()).toEqual(legacy.calculationStatus());
          for (const invalid of [{ ...first, nowSerial: NaN }, { ...first, randSeed: -1 }, { ...first, extra: () => {} }]) {
            let failure: unknown;
            try { legacy.setCalculationContext(invalid); } catch (error) { failure = error; }
            expect(failure).toBeInstanceOf(TypeError);
            await expect(api.setCalculationContext(invalid)).rejects.toEqual(failure);
          }
          const pinned = values(await api.readCells(query('A6:D6')));
          expect(pinned).toEqual(values(legacy.readCells(query('A6:D6'))));
          expect(pinned.slice(0, 2)).toEqual([
            { kind: 'number', value: first.nowSerial }, { kind: 'number', value: Math.floor(first.nowSerial) },
          ]);
          expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true });
          expect(values(await api.readCells(query('A6')))).toEqual([{ kind: 'empty' }]);
          expect(api.commands.getState('undo').enabled).toBe(false);
          expect(await api.commands.execute('redo', null)).toMatchObject({ ok: true });
          expect(values(await api.readCells(query('A6:D6')))).toEqual(pinned);

          fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: '=UNKNOWNFUNCTION()' } });
          const status = api.calculationStatus();
          legacy.editCell(0, 0, 0, '=UNKNOWNFUNCTION()');
          expect(await status).toEqual(legacy.calculationStatus());
          expect((await status).unevaluatedCells).toContainEqual({ address: 'A1', functions: ['UNKNOWNFUNCTION'] });
          expect(values(await api.readCells(query('A6:D6')))).toEqual(pinned);
          if (worker) expect(calls).toContain('calculationStatus');

          const versionBeforePin = await api.version();
          changed.mockClear();
          await api.setCalculationContext(next);
          expect(await api.version()).toBe(versionBeforePin);
          expect(changed).not.toHaveBeenCalled();
          legacy.setCalculationContext(next);
          expect(await api.applyEdits(batch('E6', ['1'], versionBeforePin))).toMatchObject({ ok: true, applied: true });
          expect(legacy.applyEdits(batch('E6', ['1'], legacy.version()))).toMatchObject({ ok: true, applied: true });
          const updated = values(await api.readCells(query('A6:D6')));
          expect(updated).toEqual(values(legacy.readCells(query('A6:D6'))));
          expect(updated).not.toEqual(pinned);
          const versionBeforeClear = await api.version();
          const now = spyOn(Date, 'now');
          const timezone = spyOn(Date.prototype, 'getTimezoneOffset').mockReturnValue(0);
          try {
            const serial = 47_000.25;
            now.mockReturnValue((serial - 25_569) * 86_400_000);
            const clear = api.setCalculationContext(null);
            const afterClear = api.applyEdits(batch('A7:B7', formulas.slice(0, 2), versionBeforeClear));
            legacy.setCalculationContext(null);
            expect(legacy.applyEdits(batch('A7:B7', formulas.slice(0, 2), legacy.version())))
              .toMatchObject({ ok: true, applied: true });
            await clear;
            expect(await afterClear).toMatchObject({ ok: true, applied: true });
            const cleared = values(await api.readCells(query('A7:B7')));
            const legacyStatus = legacy.calculationStatus();
            expect(legacyStatus.unevaluatedCells?.some(({ address }) => address === 'A7')).toBe(true);
            if (worker) {
              expect(cleared).toEqual([
                { kind: 'number', value: serial }, { kind: 'number', value: Math.floor(serial) },
              ]);
              expect(((await api.calculationStatus()).unevaluatedCells ?? []).some(({ address }) => address === 'A7')).toBe(false);
            } else {
              expect(cleared).toEqual(values(legacy.readCells(query('A7:B7'))));
              expect(await api.calculationStatus()).toEqual(legacyStatus);
            }

            for (const editSerial of [47_001.5, 47_002.75]) {
              now.mockReturnValue((editSerial - 25_569) * 86_400_000);
              fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: `=${editSerial}` } });
              legacy.editCell(0, 0, 0, `=${editSerial}`);
              const ticking = values(await api.readCells(query('A7:B7')));
              expect(ticking).toEqual(values(legacy.readCells(query('A7:B7'))));
              expect(ticking).toEqual([
                { kind: 'number', value: editSerial }, { kind: 'number', value: Math.floor(editSerial) },
              ]);
            }
          } finally {
            timezone.mockRestore();
            now.mockRestore();
          }
        });
      } finally {
        view.unmount();
        legacy.dispose();
        open?.mockRestore();
      }
    }, 20_000);

    it(`recalculates volatile formulas after pending input on the ${route} editor`, async () => {
      const seed = openWorkbook(await hostProposalWorkbook([{ name: 'Data' }]), {
        calculation: { nowSerial: 44_000, randSeed: 19 },
      });
      let file: Uint8Array;
      try {
        seed.editCells(0, ['=NOW()', '=TODAY()', '=RAND()', '=RANDBETWEEN(1,1000000)']
          .map((input, col) => ({ row: 5, col, input })));
        file = seed.save();
      } finally { seed.dispose(); }
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      const legacy = openWorkbook(file);
      let api!: XlsxAsyncEditorApi;
      const changed = mock(() => {});
      const props = { file, defaultFonts: false, onChange: changed,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await waitFor(() => expect(api).toBeDefined(), MOUNTED);
        const request = { ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'A6:D6' } }] };
        const values = (result: xlsx.XlsxReadResult) => {
          if (!result.ok) throw new Error(result.failure.message);
          return result.ranges[0].cells[0].map((cell) => cell.value);
        };
        await act(async () => {
          const pinned = { nowSerial: 45_000.75, randSeed: 42 };
          const pin = api.setCalculationContext(pinned);
          const recalculating = api.recalculate();
          legacy.setCalculationContext(pinned);
          await pin;
          expect(await recalculating).toEqual(legacy.recalculate());
          expect(values(await api.readCells(request))).toEqual(values(legacy.readCells(request)));
          expect(api.commands.getState('undo').enabled).toBe(false);
          const version = await api.version();
          changed.mockClear();
          expect(await api.recalculate()).toEqual(legacy.recalculate());
          expect(await api.version()).toBe(version);
          expect(changed).not.toHaveBeenCalled();

          const formula = view.getByTestId('xlsx-formula-input');
          fireEvent.change(formula, { target: { value: '=UNKNOWNFUNCTION()' } });
          const afterInput = api.recalculate();
          legacy.editCell(0, 0, 0, '=UNKNOWNFUNCTION()');
          const status = await afterInput;
          expect(status).toEqual(legacy.recalculate());
          expect(status.unevaluatedCells).toContainEqual({ address: 'A1', functions: ['UNKNOWNFUNCTION'] });

          const serial = 47_000.25;
          const now = spyOn(Date, 'now').mockReturnValue((serial - 1 - 25_569) * 86_400_000);
          const timezone = spyOn(Date.prototype, 'getTimezoneOffset').mockReturnValue(0);
          try {
            await api.setCalculationContext(null);
            legacy.setCalculationContext(null);
            now.mockReturnValue((serial - 25_569) * 86_400_000);
            expect(await api.recalculate()).toEqual(legacy.recalculate());
            const actual = values(await api.readCells(request));
            const expected = values(legacy.readCells(request));
            expect(actual.slice(0, 2)).toEqual(expected.slice(0, 2));
            expect(actual.slice(0, 2)).toEqual([
              { kind: 'number', value: serial }, { kind: 'number', value: Math.floor(serial) },
            ]);
            for (const rand of [actual[2], expected[2]]) {
              if (rand?.kind !== 'number') throw new Error('Expected a numeric RAND result');
              expect(Number.isFinite(rand.value)).toBe(true);
              expect(rand.value).toBeGreaterThanOrEqual(0);
              expect(rand.value).toBeLessThan(1);
            }
            for (const between of [actual[3], expected[3]]) {
              if (between?.kind !== 'number') throw new Error('Expected a numeric RANDBETWEEN result');
              expect(Number.isInteger(between.value)).toBe(true);
              expect(between.value).toBeGreaterThanOrEqual(1);
              expect(between.value).toBeLessThanOrEqual(1_000_000);
            }
          } finally {
            timezone.mockRestore();
            now.mockRestore();
          }
        });
      } finally {
        view.unmount();
        legacy.dispose();
        open?.mockRestore();
      }
    }, 20_000);

    it(`recalculates locally without publishing an update on the collaborative ${route} editor`, async () => {
      const source = openWorkbook(await hostProposalWorkbook([{ name: 'Data' }]), {
        calculation: { nowSerial: 44_000, randSeed: 19 },
      });
      let file: Uint8Array;
      try {
        source.editCell(0, 5, 0, '=NOW()');
        file = source.save();
      } finally { source.dispose(); }
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((bytes, options) =>
        createTestWorkbookSession(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), undefined, options)) : null;
      const serial = 47_000.25;
      const now = spyOn(Date, 'now').mockReturnValue((serial - 1 - 25_569) * 86_400_000);
      const timezone = spyOn(Date.prototype, 'getTimezoneOffset').mockReturnValue(0);
      const legacy = openWorkbook(file, { collaborative: true, clientId: 202 });
      let api!: XlsxAsyncEditorApi;
      const changed = mock(() => {});
      const documentChanged = mock((_change: { version: string }) => {});
      const props = { file, defaultFonts: false, collaboration: { clientId: 101 },
        onChange: changed, onDocumentChange: documentChanged,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      const legacyUpdate = mock(() => {});
      const stopLegacy = legacy.onUpdate(legacyUpdate);
      try {
        await waitFor(() => expect(api).toBeDefined(), MOUNTED);
        const request = { ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'A6' } }] };
        const replica = api.collaboration!;
        const vector = await replica.encodeStateVector();
        const update = mock(() => {});
        const stop = replica.onUpdate(update);
        try {
          const version = await api.version();
          expect(await api.readCells(request)).toMatchObject({ ok: true,
            ranges: [{ cells: [[{ value: { kind: 'number', value: serial - 1 } }]] }] });
          await act(async () => { expect(await api.recalculate()).toEqual(legacy.recalculate()); });
          expect(await api.version()).toBe(version);
          expect(await api.save()).toEqual(legacy.save());
          expect(changed).not.toHaveBeenCalled();
          expect(documentChanged).not.toHaveBeenCalled();

          now.mockReturnValue((serial - 25_569) * 86_400_000);
          await act(async () => { expect(await api.recalculate()).toEqual(legacy.recalculate()); });
          const expected = { ok: true, ranges: [{ cells: [[{ value: { kind: 'number', value: serial } }]] }] };
          expect(await api.readCells(request)).toMatchObject(expected);
          expect(legacy.readCells(request)).toMatchObject(expected);
          expect(await replica.encodeStateVector()).toEqual(vector);
          expect(update).not.toHaveBeenCalled();
          expect(legacyUpdate).not.toHaveBeenCalled();
        } finally { stop(); }
      } finally {
        stopLegacy();
        view.unmount();
        legacy.dispose();
        timezone.mockRestore();
        now.mockRestore();
        open?.mockRestore();
      }
    }, 20_000);

    for (const collaborative of [false, true]) it(`handles calculation context in the read-only ${collaborative ? 'collaborative' : 'non-collaborative'} ${route} editor`, async () => {
      const file = await hostProposalWorkbook([{ name: 'Data' }]);
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      let api!: XlsxAsyncEditorApi;
      const props = { file, readOnly: true, collaboration: collaborative ? { clientId: 101 } : undefined,
        showToolbar: false, defaultFonts: false,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await waitFor(() => expect(api).toBeDefined(), MOUNTED);
        const status = await api.calculationStatus();
        const version = await api.version();
        const setting = api.setCalculationContext({ nowSerial: 45_000.75, randSeed: 42 });
        if (collaborative) await expect(setting).rejects.toEqual(
          new TypeError('calculation context is unavailable for collaborative workbooks'));
        else await setting;
        await api.setCalculationContext(null);
        await expect(api.recalculate()).rejects.toMatchObject({ code: 'read-only', failure: { code: 'read-only' } });
        expect(await api.calculationStatus()).toEqual(status);
        expect(await api.version()).toBe(version);
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }, 20_000);

    if (worker) it('refuses recalculate and applyEdits before the worker acknowledges writable mode', async () => {
      const file = await hostProposalWorkbook([{ name: 'Data' }]);
      let session!: xlsx.WorkbookSession;
      let releaseWritable: (() => void) | undefined;
      const open = spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(async (source, options) => {
        session = await createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), (transport) => ({
          ...transport,
          listen: (listener) => transport.listen((message) => {
            const command = capturedWorkbookCommand(message);
            if (command?.kind === 'setReadOnly' && !command.payload.readOnly) {
              releaseWritable = () => listener(message);
            } else listener(message);
          }),
        }), options);
        return session;
      });
      let api!: XlsxAsyncEditorApi;
      const props = { file, showToolbar: false, defaultFonts: false,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
      const view = render(<XlsxWorkerEditor {...props} backend="peerless" readOnly />);
      try {
        await waitFor(() => {
          expect(api).toBeDefined();
          expect(session.editState.readOnly).toBe(true);
        }, MOUNTED);
        const request: XlsxEditRequest = { expectVersion: await api.version(), steps: [{ op: 'setCellInputs',
          target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } }, inputs: [['1']] }] };
        view.rerender(<XlsxWorkerEditor {...props} backend="peerless" readOnly={false} />);
        await waitFor(() => expect(releaseWritable).toBeDefined(), MOUNTED);
        await expect(api.recalculate()).rejects.toMatchObject({ code: 'read-only', failure: { code: 'read-only' } });
        await expect(api.applyEdits(request)).resolves.toMatchObject({ ok: false, failure: { code: 'read-only' } });
        await act(async () => releaseWritable!());
        await waitFor(() => expect(session.editState.readOnly).toBe(false), MOUNTED);
      } finally {
        view.unmount();
        open.mockRestore();
      }
    }, 20_000);

    it(`rejects calculation calls on a replaced ${route} document`, async () => {
      const file = await hostProposalWorkbook([{ name: 'Data' }]);
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      const opened: XlsxAsyncEditorApi[] = [];
      const editor = (bytes: Uint8Array) => {
        const props = { file: bytes, defaultFonts: false, onReady: (ready: XlsxAsyncEditorApi) => { opened.push(ready); } };
        return worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />;
      };
      const view = render(editor(file));
      try {
        await waitFor(() => expect(opened).toHaveLength(1), MOUNTED);
        const stale = opened[0];
        const input = view.getByTestId('xlsx-formula-input');
        fireEvent.compositionStart(input);
        fireEvent.change(input, { target: { value: '日本' } });
        let recalculateSettled = false;
        const recalculate = stale.recalculate();
        const markSettled = () => { recalculateSettled = true; };
        void recalculate.then(markSettled, markSettled);
        const pending = stale.setCalculationContext({ nowSerial: 45_000.75, randSeed: 42 });
        void pending.catch(() => {});
        await act(async () => {});
        expect(recalculateSettled).toBe(false);
        view.rerender(editor(file.slice()));
        await waitFor(() => expect(opened).toHaveLength(2), MOUNTED);
        await expect(recalculate).rejects.toMatchObject({ code: 'document-replaced' });
        await expect(pending).rejects.toMatchObject({ code: 'document-replaced' });
        const readClock = mock(() => 45_000.75);
        await expect(stale.setCalculationContext({ get nowSerial() { return readClock(); }, randSeed: 42 }))
          .rejects.toMatchObject({ code: 'document-replaced' });
        expect(readClock).not.toHaveBeenCalled();
        await expect(stale.calculationStatus()).rejects.toMatchObject({ code: 'document-replaced' });
        await expect(stale.recalculate()).rejects.toMatchObject({ code: 'document-replaced' });
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }, 20_000);

    async function withStructureEditor(
      sheets: Parameters<typeof hostProposalWorkbook>[0],
      run: (api: XlsxAsyncEditorApi, active: (name: string) => Promise<void>) => Promise<void>,
      readOnly = false,
    ) {
      const file = await hostProposalWorkbook(sheets);
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      let api!: XlsxAsyncEditorApi;
      const mounted = readySignal<XlsxAsyncEditorApi>();
      const props = { file, showToolbar: false, defaultFonts: false, readOnly,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await mounted.ready();
        await run(api, async (name) => {
          await waitFor(() => {
            expect(view.container.querySelector('[role="tab"][aria-selected="true"]')?.textContent).toBe(name);
          }, MOUNTED);
        });
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }

    if (worker) {
      it('preserves worker editor admission for oversized defined-name edits', async () => {
        await withStructureEditor(undefined, async (api) => {
          const request: XlsxEditRequest = { expectVersion: await api.version(), steps: [
            { op: 'deleteDefinedName', name: 'x'.repeat(17 * 1024 * 1024) },
          ] };
          expect(await api.validateEdits(request)).toMatchObject({ ok: false, failure: { code: 'limit-exceeded' } });
          await act(async () => {
            await expect(api.applyEdits(request)).rejects.toMatchObject({ code: 'edit-unsupported', status: { reason: 'invalid-command' } });
          });
        });
      });
    }

    it(`applies versioned layout batches and their refusals through the ${route} host`, async () => {
      const bytes = await layoutTestWorkbook();
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      let api!: XlsxAsyncEditorApi;
      const mounted = readySignal<XlsxAsyncEditorApi>();
      let changes = 0;
      const props = { file: bytes, showToolbar: false, defaultFonts: false,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); }, onChange: () => { changes++; } };
      const editor = (readOnly: boolean) => worker
        ? <XlsxWorkerEditor {...props} backend="peerless" readOnly={readOnly} />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} readOnly={readOnly} />;
      const view = render(editor(false));
      try {
        await mounted.ready();
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error('Expected sheet catalog');
        const sheetId = catalog.sheets[0]!.sheetId;
        const locked = catalog.sheets[1]!.sheetId;
        const target = (a1: string, id = sheetId): XlsxRangeTarget => ({ sheetId: id, range: { kind: 'a1', a1 } });
        const steps = [
          { op: 'setColumnWidth', target: target('B2:C3'), width: 21.5 },
          { op: 'setRowHeight', target: target('A5:B6'), height: 27.5 },
          { op: 'setColumnsHidden', target: target('J2:K3'), hidden: true },
          { op: 'setRowsHidden', target: target('B8:C9'), hidden: true },
          { op: 'setFreezePanes', target: target('Q40'), rows: 2, columns: 3 },
          { op: 'mergeCells', target: target('H1:I2'), across: true },
          { op: 'unmergeCells', target: target('F1:G2') },
          { op: 'setAutoFilter', target: target('A1:B3'), enabled: true },
        ] satisfies XlsxEditStep[];
        const expectVersion = await api.version();
        const request = { expectVersion, steps };
        const receipts = steps.map(({ target }, stepIndex) => ({ stepIndex, target, changed: true, changedCells: [] }));
        const previews = steps.map(({ target }, stepIndex) => ({ stepIndex, target, wouldChange: true, changedCellCount: 0 }));
        expect(await api.validateEdits(request)).toEqual({ ok: true, baseVersion: expectVersion, wouldApply: true, previews });
        let result!: XlsxEditResult;
        await act(async () => { result = await api.applyEdits(request); });
        expect(result).toEqual({ ok: true, baseVersion: expectVersion, version: await api.version(), applied: true,
          source: 'host', receipts, changedSheets: [sheetId],
          calculation: { changed: [], cycleCells: [], limitedCells: [], truncated: false } });
        expect(changes).toBe(1);
        const version = await api.version();
        const repeated = { expectVersion: version, steps };
        expect(await api.validateEdits(repeated)).toEqual({
          ok: true, baseVersion: version, wouldApply: false, previews: previews.map((preview) => ({ ...preview, wouldChange: false })),
        });
        expect(await api.applyEdits(repeated)).toMatchObject({
          ok: true, version, applied: false, changedSheets: [], receipts: receipts.map((receipt) => ({ ...receipt, changed: false })),
        });
        expect(changes).toBe(1);

        const refuse = async (request: XlsxEditRequest, code: XlsxEditFailureCode) => {
          const validation = await api.validateEdits(request);
          expect(validation).toMatchObject({ ok: false, failure: { code } });
          expect(await api.applyEdits(request) as unknown).toEqual(validation);
        };
        await refuse(request, 'stale-version');
        for (const step of steps) {
          await refuse({ expectVersion: version, steps: [{ ...step, expect: { cells: [[{}]] } }] }, 'invalid-step');
        }
        for (const step of [
          { op: 'setColumnWidth', target: target('A1'), width: NaN },
          { op: 'setRowHeight', target: target('A1'), height: Infinity },
          { op: 'setFreezePanes', target: target('A1'), rows: -1, columns: 0 },
        ] satisfies XlsxEditStep[]) {
          await refuse({ expectVersion: version, steps: [step] }, 'invalid-step');
        }
        for (const index of [0, 1, 2, 3, 5, 6, 7]) {
          await refuse({
            expectVersion: version, steps: [{ ...steps[index]!, target: target('F1:G2', locked) }],
          }, 'locked-target');
        }

        await waitFor(() => expect(api.commands.getState('undo').enabled).toBe(true));
        await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
        await waitFor(() => expect(api.commands.getState('undo').enabled).toBe(false));
        const undone = await api.version();
        expect(await api.validateEdits({ expectVersion: undone, steps })).toMatchObject({ previews });
        view.rerender(editor(true));
        await refuse({ expectVersion: undone, steps }, 'read-only');
        expect(open?.mock.calls.length ?? 0).toBe(worker ? 1 : 0);
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }, 20_000);

    it(`reads back column widths and row heights through the ${route} host`, async () => {
      const bytes = await layoutTestWorkbook();
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      let api!: XlsxAsyncEditorApi;
      const mounted = readySignal<XlsxAsyncEditorApi>();
      const props = { file: bytes, showToolbar: false, defaultFonts: false,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); } };
      const view = render(worker
        ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await mounted.ready();
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error('Expected sheet catalog');
        const sheetId = catalog.sheets[0]!.sheetId;
        const target = (a1: string): XlsxRangeTarget => ({ sheetId, range: { kind: 'a1', a1 } });
        const defaults = await api.readSheetLayout({ sheetId, columns: 'Z', rows: '200' });
        expect(defaults).toEqual({ ok: true, version: await api.version(),
          columns: [{ index: 25, width: 9.140625, hidden: false }],
          rows: [{ index: 199, height: 15, hidden: false }] });
        const sizes = [
          { op: 'setColumnWidth', target: target('B2:C3'), width: 21.5 },
          { op: 'setRowHeight', target: target('A5:B6'), height: 27.5 },
          { op: 'setColumnWidth', target: target('J1:K1'), width: 12.25 },
          { op: 'setRowHeight', target: target('A8:A9'), height: 18.75 },
        ] satisfies XlsxEditStep[];
        const hides = [
          { op: 'setColumnsHidden', target: target('J2:K3'), hidden: true },
          { op: 'setRowsHidden', target: target('B8:C9'), hidden: true },
        ] satisfies XlsxEditStep[];
        for (const steps of [sizes, hides]) {
          await act(async () => {
            expect(await api.applyEdits({ expectVersion: await api.version(), steps }))
              .toMatchObject({ ok: true, applied: true });
          });
        }
        const version = await api.version();
        expect(await api.readSheetLayout({ sheetId, columns: 'B:C', rows: '5:6' })).toEqual({ ok: true, version,
          columns: [{ index: 1, width: 21.5, hidden: false }, { index: 2, width: 21.5, hidden: false }],
          rows: [{ index: 4, height: 27.5, hidden: false }, { index: 5, height: 27.5, hidden: false }] });
        expect(await api.readSheetLayout({ sheetId, columns: 'J:K', rows: '8:9' })).toEqual({ ok: true, version,
          columns: [{ index: 9, width: 12.25, hidden: true }, { index: 10, width: 12.25, hidden: true }],
          rows: [{ index: 7, height: 18.75, hidden: true }, { index: 8, height: 18.75, hidden: true }] });
        expect(await api.readSheetLayout({ sheetId, columns: 'Z', rows: '200' })).toEqual({ ...defaults, version });
        expect(await api.readSheetLayout({ sheetId, rows: '6' })).toEqual({ ok: true, version,
          columns: [], rows: [{ index: 5, height: 27.5, hidden: false }] });
        const refused = { ok: false, version, columns: [], rows: [] };
        expect(await api.readSheetLayout({ sheetId: 'missing', columns: 'A' })).toEqual(refused);
        expect(await api.readSheetLayout({ sheetId, columns: 'A:XFD', rows: '1:83617' })).toEqual(refused);
        expect(await api.readSheetLayout({ sheetId, columns: 'A1' })).toEqual(refused);
        expect(await api.readSheetLayout({ sheetId, columns: 'A:XFD', rows: '1:83616' }))
          .toMatchObject({ ok: true, version });
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }, 20_000);

    it(`refuses removal of the last visible sheet through the ${route} route`, async () => {
      await withStructureEditor([{ name: 'Only' }, { name: 'Hidden', visibility: 'hidden' },
        { name: 'VeryHidden', visibility: 'veryHidden' }], async (api) => {
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error(catalog.failure.message);
        const request: XlsxEditRequest = { expectVersion: await api.version(),
          steps: [{ op: 'removeSheet', sheetId: catalog.sheets[0].sheetId }] };
        const preview = await api.validateEdits(request);
        expect(preview).toMatchObject({ ok: false, failure: {
          code: 'invalid-step', stepIndex: 0, message: 'A workbook needs at least one sheet.',
        } });
        await act(async () => { expect(await api.applyEdits(request)).toEqual(preview as XlsxEditRefusal); });
      });
    });

    it(`removes the active sheet, skips hidden tabs and restores the active sheet on undo through the ${route} route`, async () => {
      await withStructureEditor([{ name: 'Data' }, { name: 'Hidden', visibility: 'veryHidden' },
        { name: 'Next' }], async (api, active) => {
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error(catalog.failure.message);
        await active('Data');
        let removal!: XlsxEditResult;
        await act(async () => {
          removal = await api.applyEdits({ expectVersion: catalog.version,
            steps: [{ op: 'removeSheet', sheetId: catalog.sheets[0].sheetId }] });
        });
        if (!removal.ok) throw new Error(removal.failure.message);
        const version = removal.version;
        await active('Next');
        const remaining = await api.readCells({ ranges: [] });
        if (!remaining.ok) throw new Error(remaining.failure.message);
        const target = { sheetId: remaining.sheets[1].sheetId, range: { kind: 'a1' as const, a1: 'A1' } };
        await act(async () => {
          expect(await api.applyEdits({ expectVersion: version,
            steps: [{ op: 'setCellInputs', target, inputs: [['after removal']] }] })).toMatchObject({ ok: true, applied: true });
        });
        expect(await api.readCells({ ranges: [target] })).toMatchObject({
          ok: true, ranges: [{ cells: [[{ displayText: 'after removal' }]] }],
        });
        await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
        await active('Next');
        await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
        await active('Data');
        await act(async () => { expect(await api.commands.execute('redo', null)).toMatchObject({ ok: true }); });
        await active('Next');
      });
    });

    it(`enforces name rules and sole-step priority through the ${route} route`, async () => {
      await withStructureEditor([{ name: 'Data' }, { name: 'Other' }], async (api) => {
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error(catalog.failure.message);
        const sheetId = catalog.sheets[0].sheetId;
        const target = { sheetId, range: { kind: 'a1' as const, a1: 'A1' } };
        const version = await api.version();
        const refuse = async (request: XlsxEditRequest, failure: object) => {
          const preview = await api.validateEdits(request);
          expect(preview).toMatchObject({ ok: false, failure: { code: 'invalid-step', ...failure } });
          await act(async () => { expect(await api.applyEdits(request)).toEqual(preview as XlsxEditRefusal); });
        };
        for (const name of ['hIsToRy', '\uFEFF ', '😀'.repeat(16), 'other', "'quoted", 'bad/name']) {
          for (const step of [{ op: 'addSheet', name }, { op: 'renameSheet', sheetId, name }] as const) {
            await refuse({ expectVersion: version, steps: [step] }, { stepIndex: 0 });
          }
        }
        const precedingSteps = [
          { op: 'replaceText', target, query: 'missing', replacement: 'x' },
          { op: 'setColumnWidth', target, width: NaN },
          { op: 'addConditionalFormat', target, rule: { type: 'expression', formulas: ['1'], format: {} } },
        ] satisfies XlsxEditStep[];
        for (const step of precedingSteps) {
          for (const expectVersion of [version, 'old']) {
            await refuse({ expectVersion, history: 'none', steps: [step, { op: 'addSheet' }] },
              { stepIndex: 1, message: 'a structure edit must be the only step in its request' });
          }
        }
        await refuse({ expectVersion: 'old', history: 'none', steps: [
          { op: 'setDefinedName', name: 'BatchRate', refersTo: '7' },
          { op: 'addSheet' },
        ] }, { stepIndex: 0, message: 'a defined-name edit must be the only step in its request' });
      });
    });

    it(`preserves undo and save after refusing unrecorded structure through the ${route} route`, async () => {
      await withStructureEditor(undefined, async (api) => {
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error(catalog.failure.message);
        const target = { sheetId: catalog.sheets[0].sheetId, range: { kind: 'a1' as const, a1: 'B3' } };
        const before = await api.readCells({ ranges: [target] });
        await act(async () => {
          expect(await api.applyEdits({ expectVersion: catalog.version,
            steps: [{ op: 'setCellInputs', target, inputs: [['edited']] }] })).toMatchObject({ ok: true, applied: true });
        });
        for (const expectVersion of [await api.version(), catalog.version]) {
          const request: XlsxEditRequest = { expectVersion, history: 'none',
            steps: [{ op: 'insertRows', target, position: 'above' }] };
          const preview = await api.validateEdits(request);
          expect(preview).toMatchObject({ ok: false, failure: { code: 'invalid-step', stepIndex: 0,
            message: 'structure edits must be recorded in history' } });
          await act(async () => { expect(await api.applyEdits(request)).toEqual(preview as XlsxEditRefusal); });
        }
        await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
        const undone = await api.readCells({ ranges: [target] });
        if (!before.ok || !undone.ok) throw new Error('Expected cell reads');
        expect(undone.ranges).toEqual(before.ranges);
        const saved = openWorkbook(await api.save());
        try { expect(saved.cell(0, 2, 1).input).toBe('100'); } finally { saved.dispose(); }
      });
    });

    it(`refuses mixed structure batches on a read-only ${route} editor`, async () => {
      await withStructureEditor(undefined, async (api) => {
        const request: XlsxEditRequest = { expectVersion: await api.version(),
          steps: [{ op: 'addSheet' }, { op: 'addSheet' }] };
        const preview = await api.validateEdits(request);
        expect(preview).toMatchObject({ ok: false, failure: { code: 'read-only' } });
        await act(async () => { expect(await api.applyEdits(request)).toEqual(preview as XlsxEditRefusal); });
      }, true);
    });

    it(`rejects malformed structure numbers through the ${route} route`, async () => {
      await withStructureEditor(undefined, async (api) => {
        const version = await api.version();
        const malformed = async (result: Promise<unknown>) => {
          await expect(result).rejects.toBeInstanceOf(Error);
          await expect(result).rejects.toMatchObject({ name: 'Error', message: expect.stringMatching(/^malformed request:/) });
        };
        const refuse = async (request: XlsxEditRequest) => {
          await malformed(api.validateEdits(request));
          await act(async () => {
            const application = api.applyEdits(request);
            if (worker) {
              await expect(application).rejects.toBeInstanceOf(PeerlessWorkerCommandRefusal);
              await expect(application).rejects.toMatchObject({ code: 'edit-unsupported', status: { reason: 'invalid-command' } });
            } else {
              await malformed(application);
            }
          });
        };
        for (const number of [null, '0', -1, 1.5, Number.NaN]) {
          for (const step of [{ op: 'addSheet', index: number }, { op: 'moveSheet', sheetId: 'sheet:0', index: number },
            { op: 'deleteRows', target: { sheetId: 'sheet:0', range: { kind: 'rowCol',
              start: { row: number, col: 0 }, end: { row: 1, col: 1 } } } },
            { op: 'deleteColumns', target: { sheetId: 'sheet:0', range: { kind: 'rowCol',
              start: { row: 0, col: 0 }, end: { row: 1, col: number } } } }]) {
            await refuse({ expectVersion: version, steps: [step] } as unknown as XlsxEditRequest);
          }
        }
        await refuse({ expectVersion: version, steps: [{ op: 'addSheet', index: -1 }, { op: 'addSheet' }] });
        expect(await api.version()).toBe(version);
      });
    });

    it(`refuses oversized sheet indices as invalid steps through the ${route} route`, async () => {
      await withStructureEditor(undefined, async (api) => {
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error(catalog.failure.message);
        for (const step of [{ op: 'addSheet', index: 5_000_000_000 },
          { op: 'moveSheet', sheetId: catalog.sheets[0].sheetId, index: Number.MAX_SAFE_INTEGER }] as const) {
          const request: XlsxEditRequest = { expectVersion: catalog.version, steps: [step] };
          const preview = await api.validateEdits(request);
          expect(preview).toMatchObject({ ok: false, failure: { code: 'invalid-step', stepIndex: 0 } });
          await act(async () => { expect(await api.applyEdits(request)).toEqual(preview as XlsxEditRefusal); });
        }
      });
    });

    it(`returns the catalog ids of consecutive and indexed additions through the ${route} route`, async () => {
      await withStructureEditor(undefined, async (api) => {
        const add = async (name: string, catalogIndex: number, index?: number) => {
          let result!: XlsxEditResult;
          await act(async () => {
            result = await api.applyEdits({ expectVersion: await api.version(), steps: [{ op: 'addSheet', name, index }] });
          });
          if (!result.ok) throw new Error(result.failure.message);
          const catalog = await api.readCells({ ranges: [] });
          if (!catalog.ok) throw new Error(catalog.failure.message);
          const { sheetId } = result.receipts[0];
          expect(catalog.sheets[catalogIndex]).toMatchObject({ name, sheetId });
          if (!sheetId) throw new Error('Expected an added sheet ID');
          return { name, version: result.version, target: { sheetId, range: { kind: 'a1' as const, a1: 'A1' } } };
        };
        const history = async (id: 'undo' | 'redo') => {
          await waitFor(() => expect(api.commands.getState(id).enabled).toBe(true));
          await act(async () => { expect(await api.commands.execute(id, null)).toMatchObject({ ok: true }); });
        };
        const edit = async (version: string, ...added: Awaited<ReturnType<typeof add>>[]) => {
          await act(async () => {
            expect(await api.applyEdits({ expectVersion: version,
              steps: added.map(({ name, target }) => ({ op: 'setCellInputs', target, inputs: [[name]] })),
            })).toMatchObject({ ok: true, applied: true });
          });
          expect(await api.readCells({ ranges: added.map(({ target }) => target) })).toMatchObject({
            ok: true, ranges: added.map(({ name }) => ({ cells: [[{ displayText: name }]] })),
          });
        };
        const first = await add('Append1', 2);
        const second = await add('Append2', 3);
        await edit(second.version, first, second);
        await history('undo');
        await history('undo');
        expect(await api.readCells({ ranges: [second.target] })).toMatchObject({ ok: false, failure: { code: 'missing-target' } });
        await history('redo');
        expect(await api.readCells({ ranges: [second.target] })).toMatchObject({ ok: true });

        const front = await add('Front', 0, 0);
        await edit(front.version, front);
        await history('undo');
        await history('undo');
        await history('redo');
        const restored = await api.readCells({ ranges: [] });
        if (!restored.ok) throw new Error(restored.failure.message);
        expect(restored.sheets[0]).toMatchObject({ name: front.name, sheetId: front.target.sheetId });
      });
    });

    it(`reports sheets whose formulas were rewritten through the ${route} route`, async () => {
      await withStructureEditor([{ name: 'Data' }, { name: 'Totals' }], async (api) => {
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error(catalog.failure.message);
        const [data, totals] = catalog.sheets;
        const target = { sheetId: totals.sheetId, range: { kind: 'a1' as const, a1: 'A1' } };
        await act(async () => {
          const seeded = await api.applyEdits({ expectVersion: catalog.version,
            steps: [{ op: 'setFormulas', target, formulas: [['Data!B3']] }] });
          if (!seeded.ok) throw new Error(seeded.failure.message);
          expect(await api.applyEdits({ expectVersion: seeded.version,
            steps: [{ op: 'renameSheet', sheetId: data.sheetId, name: 'Renamed' }] })).toMatchObject({
            ok: true, changedSheets: [data.sheetId, totals.sheetId],
          });
          expect(await api.readCells({ ranges: [target] })).toMatchObject({
            ok: true, ranges: [{ cells: [[{ formula: 'Renamed!B3' }]] }],
          });
        });
      });
    });

    for (const collaborative of [false, true]) {
      const mode = collaborative ? 'collaborative' : 'standalone';
      it(`reads pending proposals and staleness through the ${route} route (${mode})`, async () => {
        const file = await hostProposalWorkbook();
        const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
          createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
        const openWorkbookHandle = workbookLoader.openWorkbook;
        let handle: WorkbookHandle | undefined;
        const opening = spyOn(workbookLoader, 'openWorkbook').mockImplementation((...args) => {
          handle = openWorkbookHandle(...args);
          return handle;
        });
        let api!: XlsxAsyncEditorApi;
        const props = { file, showToolbar: false, defaultFonts: false,
          collaboration: collaborative ? { clientId: 710 } : undefined,
          onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
        const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
        try {
          await waitFor(() => expect(api).toBeDefined(), MOUNTED);
          const workbook = handle;
          if (!workbook) throw new Error('Expected the editor workbook');
          const legacyProposals = () => workbook.listProposals().map((proposal) => ({
            ...proposal, stale: workbook.isProposalStale(proposal.id),
          }));
          const empty = await api.readProposals();
          expect(empty).toEqual({ ok: true, version: await api.version(), proposals: [] });
          expect(empty.proposals).toEqual(legacyProposals());

          const catalog = await api.readCells({ ranges: [] });
          if (!catalog.ok) throw new Error(catalog.failure.message);
          const sheetId = catalog.sheets[0].sheetId;
          const setInputs = (a1: string, inputs: string[][]): XlsxEditStep => ({
            op: 'setCellInputs', target: { sheetId, range: { kind: 'a1', a1 } }, inputs,
          });
          await act(async () => {
            expect(await api.applyEdits({ expectVersion: empty.version, steps: [
              setInputs('B2:E2', [['120', '135', '150', '=SUM(B2:D2)']]),
            ] })).toMatchObject({ ok: true, applied: true });
          });

          const ids: string[] = [];
          await act(async () => {
            for (const edit of [
              { row: 6, col: 4, input: '10' },
              { row: 1, col: 1, input: '200' },
              { row: 0, col: 0, input: '50' },
            ]) {
              const result = await api.proposeChanges!({ agentId: 'Audit agent', edits: [{ sheet: 0, ...edit }] });
              if (!result.ok) throw new Error('Expected a pending proposal');
              ids.push(result.proposal.id);
            }
          });
          const fresh = await api.readProposals();
          expect(fresh).toEqual({ ok: true, version: await api.version(), proposals: legacyProposals() });
          expect(fresh.proposals.map(({ id, stale }) => [id, stale])).toEqual(ids.map((id) => [id, false]));

          await act(async () => {
            const [edit, read] = await Promise.all([
              api.applyEdits({ expectVersion: fresh.version, steps: [
                setInputs('E7', [['999']]), setInputs('C2', [['140']]),
              ] }),
              api.readProposals(),
            ]);
            if (!edit.ok || !edit.applied) throw new Error('Expected committed cell edits');
            expect(read).toEqual({ ok: true, version: edit.version, proposals: legacyProposals() });
            expect(read.proposals.map(({ id, stale }) => [id, stale])).toEqual([
              [ids[0], true], [ids[1], true], [ids[2], false],
            ]);
          });

          const beforeDraft = workbook.version();
          fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
          const input = await waitFor(() => view.getByTestId('xlsx-cell-editor'));
          fireEvent.change(input, { target: { value: '75' } });
          expect(workbook.version()).toBe(beforeDraft);
          expect(workbook.cell(0, 0, 0).input).toBe('');
          await act(async () => {
            const read = await api.readProposals();
            expect(workbook.cell(0, 0, 0).input).toBe('75');
            expect(read).toEqual({ ok: true, version: workbook.version(), proposals: legacyProposals() });
            expect(read.version).not.toBe(beforeDraft);
            expect(read.proposals.find(({ id }) => id === ids[2])?.stale).toBe(true);
          });
        } finally {
          view.unmount();
          opening.mockRestore();
          open?.mockRestore();
        }
      });

      if (collaborative) it(`rejects a non-stale proposal accept error through the ${route} route`, async () => {
        const file = await hostProposalWorkbook();
        const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
          createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
        let api!: XlsxAsyncEditorApi;
        const props = { file, showToolbar: false, defaultFonts: false, collaboration: { clientId: 710 },
          onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
        const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
        try {
          await waitFor(() => expect(api).toBeDefined(), MOUNTED);
          await act(async () => {
            const result = await api.proposeChanges!({ agentId: 'Audit agent', edits: [{
              sheet: 0, row: 2, col: 1, input: '5', numberFormat: { type: 'custom', pattern: '0'.repeat(70_000) },
            }] });
            expect(result.ok).toBe(true);
            await expect(api.readProposals()).rejects.toThrow('invalid collaborative workbook state');
          });
        } finally {
          view.unmount();
          open?.mockRestore();
        }
      }, 20_000);

      it(`disables Undo after a host read drains cell edits on the ${route} route (${collaborative ? 'collaborative' : 'standalone'})`, async () => {
        const file = await hostProposalWorkbook();
        let workerSession: xlsx.WorkbookSession | undefined;
        const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(async (source, options) => {
          workerSession = await createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options);
          return workerSession;
        }) : null;
        let api!: XlsxAsyncEditorApi;
        const mounted = readySignal<XlsxAsyncEditorApi>();
        const props = { file, showToolbar: false, defaultFonts: false,
          collaboration: collaborative ? { clientId: 710 } : undefined,
          onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); } };
        const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
        try {
          await mounted.ready();
          const catalog = await api.readCells({ ranges: [] });
          if (!catalog.ok) throw new Error(catalog.failure.message);
          const target: XlsxRangeTarget = { sheetId: catalog.sheets[0].sheetId, range: { kind: 'a1', a1: 'B3' } };
          const plain = await api.readCells({ ranges: [target] });
          if (!plain.ok) throw new Error(plain.failure.message);
          expect(plain.ranges[0].cells[0][0]).not.toHaveProperty('input');
          expect(await api.readCells({ ranges: [target], include: [] })).toEqual(plain);
          const editAndRead = (expectVersion: string, input: string) => Promise.all([
            api.applyEdits({ expectVersion, steps: [{ op: 'setCellInputs', target, inputs: [[input]] }] }),
            api.readCells({ ranges: [target], include: ['input'] }),
          ]);

          await act(async () => {
            const [edit, read] = await editAndRead(catalog.version, '125');
            expect(edit).toMatchObject({ ok: true, applied: true });
            expect(read).toMatchObject({ ok: true, ranges: [{ cells: [[{ displayText: '125', input: '125' }]] }] });
          });
          expect(api.commands.getState('undo').enabled).toBe(true);
          await act(async () => {
            expect(await api.commands.execute('undo', null)).toEqual({ ok: true, status: 'executed' });
          });

          await act(async () => {
            const [edit, read] = await editAndRead(await api.version(), '100');
            expect(edit).toMatchObject({ ok: true, applied: false });
            expect(read).toMatchObject({ ok: true, ranges: [{ cells: [[{ displayText: '100', input: '100' }]] }] });
            if (worker) expect(workerSession?.editState).toMatchObject({ canUndo: false, canRedo: true });
            expect(api.commands.getState('redo').enabled).toBe(true);
            expect(api.commands.getState('undo').enabled).toBe(false);
          });
        } finally {
          view.unmount();
          open?.mockRestore();
        }
      });

      const undoCheck = worker ? 'empty engine undo history' : 'disabled Undo command';
      it(`matches structure edit previews and receipts through the ${route} route (${collaborative ? 'collaborative' : 'standalone'}, ${undoCheck})`, async () => {
        const file = await hostProposalWorkbook([{ name: 'Data' }, { name: 'Other' }, { name: 'Locked', protected: true }]);
        let workerSession: xlsx.WorkbookSession | undefined;
        const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(async (source, options) => {
          workerSession = await createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options);
          return workerSession;
        }) : null;
        let api!: XlsxAsyncEditorApi;
        const mounted = readySignal<XlsxAsyncEditorApi>();
        const props = { file, showToolbar: false, defaultFonts: false,
          collaboration: collaborative ? { clientId: 710 } : undefined,
          onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); } };
        const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
        try {
          await mounted.ready();
          const catalog = async () => {
            const read = await api.readCells({ ranges: [] });
            if (!read.ok) throw new Error(read.failure.message);
            return read.sheets;
          };
          const [data, other, locked] = await catalog();
          const target = (a1: string, sheetId = data.sheetId): XlsxRangeTarget => ({ sheetId, range: { kind: 'a1', a1 } });
          const cases: { step: XlsxEditStep; invalid: XlsxEditStep; cell?: string; names?: string[] }[] = [
            { step: { op: 'insertRows', target: target('A1:B2'), position: 'below' }, cell: 'B5',
              invalid: { op: 'insertRows', target: target('A1048576'), position: 'below' } },
            { step: { op: 'insertRows', target: target('A2'), position: 'above' }, cell: 'B4',
              invalid: { op: 'insertRows', target: target('A1048577'), position: 'above' } },
            { step: { op: 'insertColumns', target: target('B1:C1'), position: 'left' }, cell: 'D3',
              invalid: { op: 'insertColumns', target: target('XFD1'), position: 'right' } },
            { step: { op: 'insertColumns', target: target('A1'), position: 'right' }, cell: 'C3',
              invalid: { op: 'insertColumns', target: target('XFD1'), position: 'right' } },
            { step: { op: 'deleteRows', target: target('A1:B2') }, cell: 'B1',
              invalid: { op: 'deleteRows', target: target('A1048577') } },
            { step: { op: 'deleteColumns', target: target('A1') }, cell: 'A3',
              invalid: { op: 'deleteColumns', target: target('XFE1') } },
            { step: { op: 'addSheet' }, names: ['Data', 'Other', 'Locked', 'Sheet4'],
              invalid: { op: 'addSheet', index: 4 } },
            { step: { op: 'removeSheet', sheetId: other.sheetId }, names: ['Data', 'Locked'],
              invalid: { op: 'removeSheet', sheetId: 'missing' } },
            { step: { op: 'moveSheet', sheetId: data.sheetId, index: 1 }, names: ['Other', 'Data', 'Locked'],
              invalid: { op: 'moveSheet', sheetId: data.sheetId, index: 3 } },
            { step: { op: 'renameSheet', sheetId: data.sheetId, name: 'Renamed' }, names: ['Renamed', 'Other', 'Locked'],
              invalid: { op: 'renameSheet', sheetId: data.sheetId, name: 'Other' } },
          ];
          const names = async () => (await catalog()).map((sheet) => sheet.name);
          const read = async (a1: string) => {
            const sheet = (await catalog()).find(({ name }) => name === 'Data')!;
            const result = await api.readCells({ ranges: [target(a1, sheet.sheetId)] });
            if (!result.ok) throw new Error(result.failure.message);
            return result.ranges[0].cells[0][0].displayText;
          };
          const apply = async (request: XlsxEditRequest) => {
            let result!: XlsxEditResult;
            await act(async () => { result = await api.applyEdits(request); });
            return result;
          };
          const refuse = async (steps: XlsxEditStep[], code: XlsxEditFailureCode, expectVersion?: string) => {
            const request = { expectVersion: expectVersion ?? await api.version(), steps };
            const preview = await api.validateEdits(request);
            expect(preview).toMatchObject({ ok: false, failure: { code } });
            expect(await apply(request)).toEqual(preview as XlsxEditRefusal);
          };
          const history = async (id: 'undo' | 'redo') => {
            await waitFor(() => expect(api.commands.getState(id).enabled).toBe(true));
            await act(async () => { expect(await api.commands.execute(id, null)).toMatchObject({ ok: true }); });
          };
          const originalNames = await names();
          for (const { step, invalid, cell, names: changedNames } of cases) {
            await refuse([{ op: 'setCellInputs', target: target('A1', 'missing'), inputs: [['1']] }, step], 'invalid-step');
            if (collaborative) {
              await refuse(step.op === 'addSheet' ? [{ ...step, index: 0 }] : [step], 'unsupported');
              if (step.op !== 'addSheet') continue;
            }
            await refuse([invalid], invalid.op === 'removeSheet' ? 'missing-target' : 'invalid-step');
            if ('target' in step) {
              await refuse([{ ...step, target: { ...step.target, sheetId: 'missing' } }], 'missing-target');
              await refuse([{ ...step, target: { ...step.target, sheetId: locked.sheetId } }], 'locked-target');
            }
            const expectVersion = await api.version();
            const request = { expectVersion, steps: [step] };
            const preview = await api.validateEdits(request);
            expect(preview).toMatchObject({ ok: true, baseVersion: expectVersion, wouldApply: true,
              previews: [{ stepIndex: 0, wouldChange: true, changedCellCount: 0 }] });
            const result = await apply(request);
            expect(result).toMatchObject({ ok: true, baseVersion: expectVersion, version: await api.version(), applied: true,
              receipts: [{ stepIndex: 0, changed: true, changedCells: [] }] });
            if (!result.ok || !preview.ok) throw new Error('Expected a structure edit');
            expect(result.receipts[0].target).toEqual(preview.previews[0].target);
            if ('target' in step) expect(result.receipts[0].target).toEqual(step.target);
            if (cell) expect(await read(cell)).toBe('100');
            expect(await names()).toEqual(changedNames ?? originalNames);
            await refuse([step], 'stale-version', expectVersion);
            if (cell || step.op === 'moveSheet' || step.op === 'removeSheet') {
              const moved = (await catalog()).find(({ name }) => name === 'Data')!;
              const edited = target(cell ?? 'B3', moved.sheetId);
              expect(await apply({ expectVersion: result.version, steps: [
                { op: 'setCellInputs', target: edited, inputs: [['follow-up']] },
              ] })).toMatchObject({ ok: true, applied: true });
              expect(await read(cell ?? 'B3')).toBe('follow-up');
              await history('undo');
            }
            if (step.op === 'addSheet') {
              const sheets = await catalog();
              const added = sheets[sheets.length - 1];
              const { sheetId } = result.receipts[0];
              if (!sheetId) throw new Error('Expected an added sheet ID');
              expect(sheetId).toBe(added.sheetId);
              expect(await apply({ expectVersion: result.version, steps: [
                { op: 'setCellInputs', target: target('A1', sheetId), inputs: [['new']] },
              ] })).toMatchObject({ ok: true, receipts: [{ target: target('A1', added.sheetId), changed: true }] });
              await history('undo');
            }
            await history('undo');
            expect(await names()).toEqual(originalNames);
            expect(await read('B3')).toBe('100');
            if (worker) {
              expect(workerSession?.editState.canUndo).toBe(false);
            } else {
              await waitFor(() => expect(api.commands.getState('undo').enabled).toBe(false));
            }
            await history('redo');
            if (cell) expect(await read(cell)).toBe('100');
            expect(await names()).toEqual(changedNames ?? originalNames);
            await history('undo');
          }
          if (!collaborative) {
            const expectVersion = await api.version();
            const result = await apply({ expectVersion, steps: [{ op: 'addSheet', name: 'First', index: 0 }] });
            if (!result.ok) throw new Error(result.failure.message);
            const [added, shifted] = await catalog();
            expect(added.name).toBe('First');
            expect(result.receipts[0].sheetId).toBe(added.sheetId);
            expect(shifted.name).toBe('Data');
            if (worker) await refuse([{ op: 'renameSheet', sheetId: 'sheet:3', name: 'Missing' }], 'missing-target');
            else expect((await catalog())[3].name).toBe('Locked');
            await history('undo');
            if (worker) await refuse([{ op: 'renameSheet', sheetId: added.sheetId, name: 'Missing' }], 'missing-target');
            else {
              await refuse([{ op: 'renameSheet', sheetId: added.sheetId, name: 'Stale' }], 'stale-version', result.version);
              expect((await catalog())[0]).toMatchObject({ name: 'Data', sheetId: added.sheetId });
            }
            await history('redo');
            const [restored] = await catalog();
            expect(restored.sheetId).toBe(added.sheetId);
            expect(await apply({ expectVersion: await api.version(),
              steps: [{ op: 'renameSheet', sheetId: restored.sheetId, name: 'Renamed' }],
            })).toMatchObject({ ok: true, applied: true });
            expect(await names()).toEqual(['Renamed', ...originalNames]);
          }
        } finally {
          view.unmount();
          open?.mockRestore();
        }
      }, 45_000);
    }
  }

  it('rejects non-finite fields in existing worker batch commands', async () => {
    const session = await createTestWorkbookSession(await hostProposalWorkbook());
    try {
      const expectVersion = await session.call.version();
      const target = { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } } as const;
      const invalid = [
        { op: 'setCellValues', target, values: [[{ kind: 'number', value: 1, extra: NaN }]] },
        { op: 'replaceText', target, query: 'x', replacement: 'y', matchCase: NaN },
      ] as unknown as XlsxEditStep[];
      for (const [index, step] of invalid.entries()) {
        const status = await session.submit({ ...session.commandIdentity, seq: index + 1, basis: session.confirmedBasis,
          kind: 'applyEdits', payload: { args: [{ expectVersion, steps: [step] }] } });
        expect(status).toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
        expect(status.result).toBeUndefined();
      }
    } finally { await session.dispose(); }
  });

  it('preserves legacy worker batch preflight and its sequence-zero validation', async () => {
    const session = await createTestWorkbookSession(await hostProposalWorkbook());
    try {
      const expectVersion = await session.call.version();
      const step = (a1: string, sheetId = 'sheet:0'): Extract<XlsxEditStep, { op: 'setCellInputs' }> => ({
        op: 'setCellInputs', target: { sheetId, range: { kind: 'a1', a1 } }, inputs: [['1']],
      });
      const missing = step('A1', 'missing');
      expect(await session.call.validateEdits({ expectVersion, steps: [missing] })).toEqual({
        ok: false, version: expectVersion,
        failure: { code: 'missing-target', message: 'no sheet has the id "missing"', stepIndex: 0, target: missing.target },
      });
      const requests = [{ expectVersion: 'stale', steps: [step('A1')] },
        ...['bad', 'C3:A1', 'A01'].map((a1) => ({ expectVersion, steps: [step(a1)] }))];
      for (const [index, request] of requests.entries()) {
        const status = await session.submit({ ...session.commandIdentity, seq: index + 1, basis: session.confirmedBasis,
          kind: 'applyEdits', payload: { args: [request] } });
        expect(status).toMatchObject({ status: 'refused', reason: index === 0 ? 'stale-version' : 'missing-target', committed: false });
        expect(status.result).toBeUndefined();
      }
      expect(await session.submit({ ...session.commandIdentity, seq: 5, basis: session.confirmedBasis,
        kind: 'applyOps', payload: { args: [[{ type: 'removeSheet', index: 0 }]] } })).toMatchObject({ status: 'applied' });
      const layout: XlsxEditStep = { op: 'setColumnWidth', width: 21, target: step('A1').target };
      const request = { expectVersion: await session.call.version(), steps: [layout] };
      const validation = await session.call.validateEdits(request);
      expect(validation).toEqual({ ok: false, version: request.expectVersion,
        failure: { code: 'missing-target', message: 'no sheet has the id "sheet:0"', stepIndex: 0, target: layout.target } });
      expect(await session.submit({ ...session.commandIdentity, seq: 6, basis: session.confirmedBasis,
        kind: 'applyEdits', payload: { args: [request] } })).toMatchObject({ status: 'refused', result: validation });
    } finally { await session.dispose(); }
  });

  it('applies worker batches when steps shadows Array.prototype.some', async () => {
    const session = await createTestWorkbookSession(await hostProposalWorkbook());
    try {
      const target = { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } } as const;
      const cases: XlsxEditStep[] = [
        { op: 'setCellInputs', target, inputs: [['1']] },
        { op: 'setColumnWidth', target, width: 21 },
      ];
      for (const [index, step] of cases.entries()) {
        const request: XlsxEditRequest = {
          expectVersion: await session.call.version(), steps: Object.assign([step], { some: null }),
        };
        expect(await session.submit({ ...session.commandIdentity, seq: index + 1, basis: session.confirmedBasis,
          kind: 'applyEdits', payload: { args: [request] } })).toMatchObject({ status: 'applied', committed: true });
      }
    } finally { await session.dispose(); }
  });

  it('validates worker batches when steps shadows Array.prototype.some', async () => {
    const session = await createTestWorkbookSession(await hostProposalWorkbook());
    try {
      const target = { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } } as const;
      const expectVersion = await session.call.version();
      const request: XlsxEditRequest = { expectVersion, steps: [{ op: 'setCellInputs', target, inputs: [['1']] }] };
      expect(await session.submit({ ...session.commandIdentity, seq: 1, basis: session.confirmedBasis,
        kind: 'applyEdits', payload: { args: [request] } })).toMatchObject({ status: 'applied', committed: true });

      const version = await session.call.version();
      const steps: XlsxEditStep[] = [{ op: 'setCellInputs', target, inputs: [['2']] }];
      const expected = await session.call.validateEdits({ expectVersion: version, steps });
      expect(expected).toMatchObject({ ok: true, baseVersion: version, wouldApply: true });
      expect(await session.call.validateEdits({ expectVersion: version, steps: Object.assign(steps, { some: null }) }))
        .toEqual(expected);
    } finally { await session.dispose(); }
  });

  it('matches worker and in-thread results, refusals and undo for each layout operation', async () => {
    const bytes = await layoutTestWorkbook();
    const run = async (worker: boolean) => {
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      let api!: XlsxAsyncEditorApi;
      const mounted = readySignal<XlsxAsyncEditorApi>();
      const props = { file: bytes, showToolbar: false, defaultFonts: false,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" /> : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await mounted.ready();
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error('Expected sheet catalog');
        const [sheet, locked] = catalog.sheets;
        const target = (a1: string, sheetId = sheet!.sheetId): XlsxRangeTarget => ({ sheetId, range: { kind: 'a1', a1 } });
        const cases: [Extract<XlsxEditStep, { target: XlsxRangeTarget }>, Partial<XlsxEditStep>][] = [
          [{ op: 'setColumnWidth', target: target('B1'), width: 21 }, { width: NaN }],
          [{ op: 'setRowHeight', target: target('A5'), height: 27 }, { height: Infinity }],
          [{ op: 'setColumnsHidden', target: target('J2'), hidden: true }, { target: target('XFE1') }],
          [{ op: 'setRowsHidden', target: target('B8'), hidden: true }, { target: target('A1048577') }],
          [{ op: 'setFreezePanes', target: target('A1'), rows: 2, columns: 3 }, { columns: -Infinity }],
          [{ op: 'mergeCells', target: target('H1:I2'), across: true }, { target: target('H1') }],
          [{ op: 'unmergeCells', target: target('F1:G1') }, { target: target('G1:H1') }],
          [{ op: 'setAutoFilter', target: target('A1:B3'), enabled: true }, { target: target('A0') }],
        ];
        const snapshot = async () => {
          let saved!: Uint8Array;
          await act(async () => { saved = await api.save(); });
          const zip = await JSZip.loadAsync(saved);
          const attributes = async (path: string, selector: string) => {
            const xml = new DOMParser().parseFromString(await zip.file(path)!.async('string'), 'application/xml');
            return Array.from(xml.querySelectorAll(selector), (element) => [element.localName, element.textContent,
              Array.from(element.attributes, ({ name, value }) => [name, value]).sort()]);
          };
          return [await attributes('xl/worksheets/sheet1.xml', 'col, row[ht], row[hidden="1"], pane, mergeCell, autoFilter'),
            await attributes('xl/workbook.xml', 'definedName')];
        };
        const before = await snapshot();
        const refuse = async (steps: XlsxEditStep[], code: XlsxEditFailureCode) => {
          const expectVersion = await api.version();
          const request = { expectVersion, steps };
          const validation = await api.validateEdits(request);
          expect(validation).toMatchObject({ ok: false, version: expectVersion, failure: { code } });
          await act(async () => { expect(await api.applyEdits(request) as unknown).toEqual(validation); });
          if (validation.ok) throw new Error('Expected a refusal');
          return validation.failure;
        };
        const outcomes = [];
        for (const [step, invalid] of cases) {
          const expectVersion = await api.version();
          let result!: XlsxEditResult;
          await act(async () => { result = await api.applyEdits({ expectVersion, steps: [step] }); });
          expect(result).toMatchObject({ ok: true, baseVersion: expectVersion, version: await api.version(), applied: true,
            receipts: [{ stepIndex: 0, changed: true, changedCells: [] }] });
          if (!result.ok) throw new Error('Expected a layout edit');
          await waitFor(() => expect(api.commands.getState('undo').enabled).toBe(true));
          await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
          expect(await snapshot()).toEqual(before);
          const missing = { ...step, target: target('A1', 'missing') };
          const missingFailure = await refuse([missing], 'missing-target');
          expect(missingFailure).toEqual({ code: 'missing-target', message: 'no sheet has the id "missing"', stepIndex: 0, target: missing.target });
          const protectedFailure = step.op === 'setFreezePanes' ? null :
            await refuse([{ ...step, target: { ...step.target, sheetId: locked!.sheetId } }], 'locked-target');
          outcomes.push({ result: { ...result, baseVersion: 'before', version: 'after' }, missingFailure, protectedFailure,
            invalid: await refuse([{ ...step, ...invalid } as XlsxEditStep], 'invalid-step') });
        }
        const width = cases[0]![0] as Extract<XlsxEditStep, { op: 'setColumnWidth' }>;
        const missing = { ...width, target: target('A1', 'missing') };
        const order = await refuse([{ ...width, width: -1 }, missing], 'invalid-step');
        expect(order.stepIndex).toBe(0);
        const limit = await refuse(Array.from({ length: 129 }, () => missing), 'limit-exceeded');
        const freezeRows = await refuse([{ op: 'setFreezePanes', target: target('A1'), rows: NaN, columns: 0 }], 'invalid-step');
        return { outcomes, order, limit, freezeRows, before };
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    };
    expect(await run(true)).toEqual(await run(false));
  }, 45_000);

  for (const worker of [false, true]) {
    const route = worker ? 'worker' : 'in-thread';
    it(`reads imported conditional format kinds and paged defined names through the ${route} host`, async () => {
      const zip = await JSZip.loadAsync(await hostProposalWorkbook());
      const rules = [
        ['cellIs', ' operator="greaterThan"', '<formula>1</formula>'],
        ['expression', '', '<formula>A1&gt;1</formula>'],
        ['colorScale', '', '<colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFF0000"/><color rgb="FF00FF00"/></colorScale>'],
        ['dataBar', '', '<dataBar><cfvo type="formula" val="A1"/><cfvo type="max"/><color rgb="FF0000FF"/></dataBar>'],
        ['iconSet', '', '<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>'],
        ['top10', ' rank="10"', ''],
        ['uniqueValues', '', ''], ['duplicateValues', '', ''],
        ['containsText', ' operator="containsText" text="a"', '<formula>ISNUMBER(SEARCH("a",A1))</formula>'],
        ['notContainsText', ' operator="notContains" text="a"', '<formula>ISERROR(SEARCH("a",A1))</formula>'],
        ['beginsWith', ' operator="beginsWith" text="a"', '<formula>LEFT(A1,1)="a"</formula>'],
        ['endsWith', ' operator="endsWith" text="a"', '<formula>RIGHT(A1,1)="a"</formula>'],
        ['containsBlanks', '', '<formula>LEN(TRIM(A1))=0</formula>'],
        ['notContainsBlanks', '', '<formula>LEN(TRIM(A1))&gt;0</formula>'],
        ['containsErrors', '', '<formula>ISERROR(A1)</formula>'],
        ['notContainsErrors', '', '<formula>NOT(ISERROR(A1))</formula>'],
        ['timePeriod', ' timePeriod="today"', '<formula>A1=TODAY()</formula>'],
        ['aboveAverage', ' aboveAverage="1"', ''],
      ] as const;
      const sheetPath = 'xl/worksheets/sheet1.xml';
      const sheetXml = await zip.file(sheetPath)!.async('string');
      const ruleXml = rules.map(([type, attributes, body], index) =>
        `<cfRule type="${type}" priority="${index + 1}"${attributes}>${body}</cfRule>`).join('');
      zip.file(sheetPath, sheetXml.replace('</worksheet>',
        `<conditionalFormatting sqref="A1:A3 C1:C3">${ruleXml}</conditionalFormatting></worksheet>`));
      const workbookPath = 'xl/workbook.xml';
      const workbookXml = await zip.file(workbookPath)!.async('string');
      zip.file(workbookPath, workbookXml.replace('</workbook>', `<definedNames>
        <definedName name="Rate">1</definedName>
        <definedName name="Rate" localSheetId="0" hidden="1">2</definedName>
        <definedName name="Rate" localSheetId="1">3</definedName>
      </definedNames></workbook>`));
      const file = await zip.generateAsync({ type: 'uint8array' });
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      const legacy = openWorkbook(file);
      let api!: XlsxAsyncEditorApi;
      const props = { file, showToolbar: false, defaultFonts: false, onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await waitFor(() => expect(api).toBeDefined(), MOUNTED);
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error(catalog.failure.message);
        const [first, second] = catalog.sheets;
        const version = await api.version();
        const listed = await api.readConditionalFormats({ sheetId: first.sheetId });
        expect(listed).toEqual({ ok: true, version, rules: legacy.conditionalFormats(0) });
        expect(listed.rules.map(({ type }) => type)).toEqual(rules.map(([type]) => type));
        expect(await api.readConditionalFormats({ sheetId: second.sheetId })).toEqual({ ok: true, version, rules: [] });
        expect(await api.readConditionalFormats({ sheetId: 'missing' })).toEqual({ ok: false, version, rules: [] });

        for (const request of [{ scope: 0 }, { scope: 1 }, { scope: null }, { limit: 1 }, { offset: 1, limit: 1 }, { offset: 3 }]) {
          expect(await api.readDefinedNames(request)).toEqual({ ...legacy.listDefinedNames(request), version });
        }
        expect(await api.readDefinedNames()).toEqual({ ...legacy.listDefinedNames(), version });
        expect(await api.readDefinedNames()).toMatchObject({ total: 3, items: [{ scope: null }, { scope: 0 }, { scope: 1 }] });
        expect(() => legacy.listDefinedNames({ limit: 101 })).toThrow('limit must be between 1 and 100');
        await expect(api.readDefinedNames({ limit: 101 })).rejects.toThrow('limit must be between 1 and 100');
      } finally {
        view.unmount();
        legacy.dispose();
        open?.mockRestore();
      }
    }, 20_000);

    it(`adds, reads and removes a data validation through the ${route} host`, async () => {
      const bytes = await layoutTestWorkbook();
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      let api!: XlsxAsyncEditorApi;
      const props = { file: bytes, showToolbar: false, defaultFonts: false, onReady: (ready: XlsxAsyncEditorApi) => { api = ready; } };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
      try {
        await waitFor(() => expect(api).toBeDefined(), MOUNTED);
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error(catalog.failure.message);
        const { sheetId } = catalog.sheets[0];
        const target = { sheetId, range: { kind: 'a1' as const, a1: 'K1:K4' } };
        const rule = { type: 'list' as const, values: ['Yes', 'No'] };
        const apply = async (step: XlsxEditStep) =>
          expect(await api.applyEdits({ expectVersion: await api.version(), steps: [step] })).toMatchObject({ ok: true, applied: true });
        await apply({ op: 'addDataValidation', target, rule });
        expect(await api.readDataValidations({ sheetId, range: 'K2' }))
          .toMatchObject({ ok: true, version: await api.version(), rules: [{ ranges: ['K1:K4'], rule }] });
        await apply({ op: 'removeDataValidation', target });
        expect((await api.readDataValidations({ sheetId })).rules).toEqual([]);
        expect(await api.readDataValidations({ sheetId: 'missing' })).toMatchObject({ ok: false, rules: [] });
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }, 20_000);

    it(`applies format and name batches through the ${route} host`, async () => {
      const bytes = await layoutTestWorkbook();
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      let api!: XlsxAsyncEditorApi;
      const mounted = readySignal<XlsxAsyncEditorApi>();
      const props = { file: bytes, showToolbar: false, defaultFonts: false,
        onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); } };
      const editor = (readOnly: boolean) => worker
        ? <XlsxWorkerEditor {...props} backend="peerless" readOnly={readOnly} />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} readOnly={readOnly} />;
      const view = render(editor(false));
      try {
        await mounted.ready();
        const catalog = await api.readCells({ ranges: [] });
        if (!catalog.ok) throw new Error('Expected sheet catalog');
        const [sheet, protectedSheet] = catalog.sheets;
        if (!sheet || !protectedSheet) throw new Error('Expected two sheets');
        const { sheetId } = sheet;
        const protectedId = protectedSheet.sheetId;
        const target = { sheetId, range: { kind: 'a1', a1: 'B3' } } as const;
        const add = {
          op: 'addConditionalFormat', target,
          rule: { type: 'cellIs', operator: 'greaterThan', formulas: ['4'], format: { bold: true } },
        } satisfies XlsxEditStep;
        const set = { op: 'setDefinedName', name: 'BatchRate', refersTo: '7', scope: protectedId, hidden: true } satisfies XlsxEditStep;
        const del = { op: 'deleteDefinedName', name: set.name, scope: protectedId } satisfies XlsxEditStep;
        const apply = async (step: XlsxEditStep, changed = true) => {
          const expectVersion = await api.version();
          const request = { expectVersion, steps: [step] };
          const preview = await api.validateEdits(request);
          if (!preview.ok) throw new Error(preview.failure.message);
          expect(preview.wouldApply).toBe(changed);
          expect(preview.previews[0]).not.toHaveProperty('ruleId');
          expect(await api.version()).toBe(expectVersion);
          let result!: XlsxEditResult;
          await act(async () => { result = await api.applyEdits(request); });
          if (!result.ok) throw new Error(result.failure.message);
          expect(result).toMatchObject({
            baseVersion: expectVersion, version: await api.version(), applied: changed,
            receipts: [{ stepIndex: 0, target: preview.previews[0]!.target, changed, changedCells: [] }],
          });
          expect(result.changedSheets).toEqual(step.op === 'addConditionalFormat' || step.op === 'removeConditionalFormat' ? [sheetId] : []);
          const receipt = result.receipts[0]!;
          if (step.op !== 'addConditionalFormat') expect(receipt).not.toHaveProperty('ruleId');
          return receipt;
        };
        const refuse = async (steps: XlsxEditStep[], code: XlsxEditFailureCode, stepIndex = 0, history?: 'none') => {
          const request: XlsxEditRequest = { expectVersion: await api.version(), steps, ...(history && { history }) };
          const validation = await api.validateEdits(request);
          expect(validation).toMatchObject({ ok: false, failure: { code, stepIndex } });
          await act(async () => {
            const result = await api.applyEdits(request);
            expect(result as unknown).toEqual(validation);
            expect(result).not.toHaveProperty('receipts');
          });
          return validation;
        };
        const undo = async () => {
          await waitFor(() => expect(api.commands.getState('undo').enabled).toBe(true));
          await act(async () => { expect(await api.commands.execute('undo', null)).toMatchObject({ ok: true }); });
        };
        const savedCount = async (path: string, selector: string) => {
          let saved!: Uint8Array;
          await act(async () => { saved = await api.save(); });
          const zip = await JSZip.loadAsync(saved);
          const xml = new DOMParser().parseFromString(await zip.file(path)!.async('string'), 'application/xml');
          return xml.querySelectorAll(selector).length;
        };
        const rules = () => savedCount('xl/worksheets/sheet1.xml', 'cfRule');
        const names = () => savedCount('xl/workbook.xml', 'definedName[name="BatchRate"][localSheetId="1"][hidden="1"]');
        const readRules = () => api.readConditionalFormats({ sheetId });
        const readNames = () => api.readDefinedNames({ scope: 1 });

        expect(await readRules()).toEqual({ ok: true, version: await api.version(), rules: [] });
        expect(await readNames()).toEqual({ version: await api.version(), items: [], total: 0, nextOffset: null });
        await refuse([{ ...add, rule: { ...add.rule, formulas: [] } }], 'invalid-step');
        await refuse([{ ...add, target: { ...target, sheetId: protectedId } }], 'locked-target');
        expect(await refuse([add, add], 'overlapping-steps', 1)).toMatchObject({ failure: { conflictingStepIndex: 0 } });
        const first = await apply(add);
        expect(await rules()).toBe(1);
        expect(await readRules()).toMatchObject({ ok: true, version: await api.version(), rules: [
          { id: first.ruleId, range: 'B3', type: 'cellIs', operator: 'greaterThan', formulas: ['4'], format: { bold: true } },
        ] });
        await undo();
        expect(await rules()).toBe(0);
        expect(await readRules()).toEqual({ ok: true, version: await api.version(), rules: [] });
        const added = await apply(add);
        const ruleId = added.ruleId;
        if (!ruleId || !first.ruleId) throw new Error('Expected committed conditional format ids');
        const addedRules = (await readRules()).rules;
        const remove = { op: 'removeConditionalFormat', sheetId, ruleId } satisfies XlsxEditStep;
        await refuse([{ ...remove, ruleId: '' }], 'invalid-step');
        await refuse([{ ...remove, ruleId: 'missing' }], 'missing-target');
        await apply(remove);
        expect(await rules()).toBe(0);
        expect(await readRules()).toEqual({ ok: true, version: await api.version(), rules: [] });
        await undo();
        expect(await rules()).toBe(1);
        expect(await readRules()).toEqual({ ok: true, version: await api.version(), rules: addedRules });

        await refuse([{ ...set, name: 'A1' }], 'invalid-step');
        await refuse([{ ...del, scope: 'missing' }], 'missing-target');
        for (const step of [set, del]) {
          expect(await refuse([add, step], 'invalid-step', 1)).toMatchObject({ failure: { message: expect.stringContaining('only step') } });
        }
        for (const step of [add, remove, set, del]) {
          expect(await refuse([step], 'invalid-step', 0, 'none')).toMatchObject({ failure: { message: expect.stringContaining('history') } });
        }
        expect((await apply(set)).target.sheetId).toBe(protectedId);
        expect(await names()).toBe(1);
        const batchRate = { name: set.name, refersTo: set.refersTo, scope: 1, hidden: true };
        expect(await readNames()).toEqual({ version: await api.version(), items: [batchRate], total: 1, nextOffset: null });
        await undo();
        expect(await names()).toBe(0);
        expect((await readNames()).items).toEqual([]);
        await apply(set);
        expect((await apply(del)).target.sheetId).toBe(protectedId);
        expect(await names()).toBe(0);
        expect((await readNames()).items).toEqual([]);
        await undo();
        expect(await names()).toBe(1);
        expect((await readNames()).items).toEqual([batchRate]);
        await apply(del);
        await apply(del, false);
        const blocked = { expectVersion: 'stale', history: 'none', steps: [add, set] } satisfies XlsxEditRequest;
        view.rerender(editor(true));
        const validation = await api.validateEdits(blocked);
        expect(validation).toMatchObject({ ok: false, failure: { code: 'read-only' } });
        expect(await api.applyEdits(blocked) as unknown).toEqual(validation);
        expect(await readRules()).toEqual({ ok: true, version: await api.version(), rules: addedRules });
        expect(await api.readConditionalFormats({ sheetId: 'missing' })).toEqual({ ok: false, version: await api.version(), rules: [] });
        expect(await readNames()).toEqual({ version: await api.version(), items: [], total: 0, nextOffset: null });
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }, 30_000);

    it(`admits format, name and layout reads after pending input and rejects stale ${route} reads`, async () => {
      const file = await hostProposalWorkbook();
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
        createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
      const opened: XlsxAsyncEditorApi[] = [];
      const onReady = (api: XlsxAsyncEditorApi) => { opened.push(api); };
      const editor = (bytes: Uint8Array) => {
        const props = { file: bytes, defaultFonts: false, onReady };
        return worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />;
      };
      const view = render(editor(file));
      try {
        await waitFor(() => expect(opened).toHaveLength(1), MOUNTED);
        const [api] = opened;
        const request = { sheetId: 'sheet:0' };
        const bounds = { scope: null, limit: 1 };
        const layoutRequest = { sheetId: 'sheet:0', columns: 'A' };
        const input = view.getByTestId('xlsx-formula-input');
        const before = await api.version();
        await act(async () => {
          fireEvent.change(input, { target: { value: 'Committed first' } });
          const formats = api.readConditionalFormats(request);
          const names = api.readDefinedNames(bounds);
          const layout = api.readSheetLayout(layoutRequest);
          request.sheetId = 'missing';
          bounds.limit = 101;
          layoutRequest.sheetId = 'missing';
          layoutRequest.columns = 'A1';
          const [formatResult, nameResult, layoutResult] = await Promise.all([formats, names, layout]);
          expect(formatResult).toEqual({ ok: true, version: await api.version(), rules: [] });
          expect(nameResult.version).toBe(formatResult.version);
          expect(layoutResult).toEqual({ ok: true, version: formatResult.version,
            columns: [{ index: 0, width: 9.140625, hidden: false }], rows: [] });
          expect(formatResult.version).not.toBe(before);
        });
        fireEvent.compositionStart(input);
        const pending = Promise.allSettled([api.readConditionalFormats(request), api.readDefinedNames(),
          api.readSheetLayout(layoutRequest)]);
        view.rerender(editor(file.slice()));
        await waitFor(() => expect(opened).toHaveLength(2), MOUNTED);
        for (const result of await pending) {
          expect(result).toMatchObject({ status: 'rejected', reason: { code: 'document-replaced' } });
        }
        await expect(api.readConditionalFormats(request)).rejects.toMatchObject({ code: 'document-replaced' });
        await expect(api.readDefinedNames()).rejects.toMatchObject({ code: 'document-replaced' });
        await expect(api.readSheetLayout(layoutRequest)).rejects.toMatchObject({ code: 'document-replaced' });

        let refusedFormats!: Promise<unknown>;
        let refusedNames!: Promise<unknown>;
        let refusedLayout!: Promise<unknown>;
        await act(async () => {
          fireEvent.change(view.getByTestId('xlsx-formula-input'), { target: { value: 'x'.repeat(32_768) } });
          const current = opened[1];
          refusedFormats = current.readConditionalFormats({ sheetId: 'sheet:0' });
          refusedNames = current.readDefinedNames();
          refusedLayout = current.readSheetLayout({ sheetId: 'sheet:0', rows: '1' });
          await Promise.allSettled([refusedFormats, refusedNames, refusedLayout]);
        });
        await expect(refusedFormats).rejects.toMatchObject({ code: 'input-failed' });
        await expect(refusedNames).rejects.toMatchObject({ code: 'input-failed' });
        await expect(refusedLayout).rejects.toMatchObject({ code: 'input-failed' });
      } finally {
        view.unmount();
        open?.mockRestore();
      }
    }, 20_000);
  }

  for (const worker of [false, true]) {
    const route = worker ? 'worker' : 'in-thread';
    for (const collaborative of [false, true]) {
      const mode = collaborative ? 'collaborative' : 'standalone';
      it(`scopes conditional format batches to each sheet through the ${route} host (${mode})`, async () => {
        const file = await hostProposalWorkbook();
        const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
          createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
        const openWorkbookHandle = workbookLoader.openWorkbook;
        let handle: WorkbookHandle | undefined;
        const opening = spyOn(workbookLoader, 'openWorkbook').mockImplementation((...args) => {
          handle = openWorkbookHandle(...args);
          return handle;
        });
        let api!: XlsxAsyncEditorApi;
        const mounted = readySignal<XlsxAsyncEditorApi>();
        const props = {
          file, showToolbar: false, defaultFonts: false,
          collaboration: collaborative ? { clientId: 9303 } : undefined,
          onReady: (ready: XlsxAsyncEditorApi) => { api = ready; mounted.onReady(ready); },
        };
        const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" />
          : <XlsxEditor {...props} experimentalWorkerOpen={false} />);
        try {
          await mounted.ready();
          const workbook = handle;
          if (!workbook) throw new Error('Expected the editor workbook');
          const catalog = await api.readCells({ ranges: [] });
          if (!catalog.ok) throw new Error(catalog.failure.message);
          const [first, second] = catalog.sheets;
          if (!first || !second) throw new Error('Expected two sheets');
          const add = (sheetId: string, a1: string): XlsxEditStep => ({
            op: 'addConditionalFormat', target: { sheetId, range: { kind: 'a1', a1 } },
            rule: { type: 'expression', formulas: ['1'], format: { bold: true } },
          });
          const apply = async (request: XlsxEditRequest) => {
            let result!: XlsxEditResult;
            await act(async () => { result = await api.applyEdits(request); });
            return result;
          };
          const rules = () => [workbook.conditionalFormats(0), workbook.conditionalFormats(1)] as const;
          expect(await apply({ expectVersion: await api.version(), steps: [add(first.sheetId, 'E1')] }))
            .toMatchObject({ ok: true, applied: true });
          const before = rules();
          const addFirst = add(first.sheetId, 'A1:A5');
          const overlapping = { expectVersion: await api.version(), steps: [addFirst, add(first.sheetId, 'C1:C5')] };
          const refusal = await api.validateEdits(overlapping);
          expect(refusal).toMatchObject({ ok: false, failure: { code: 'overlapping-steps', stepIndex: 1, conflictingStepIndex: 0 } });
          if (refusal.ok) throw new Error('Expected an overlapping-steps refusal');
          expect(rules()).toEqual(before);
          expect(await apply(overlapping)).toEqual(refusal);
          expect(rules()).toEqual(before);

          const applied = await apply({ expectVersion: await api.version(), steps: [addFirst, add(second.sheetId, 'C1:C5')] });
          if (!applied.ok || !applied.applied) throw new Error('Expected a committed conditional format batch');
          const firstRuleId = applied.receipts[0]?.ruleId;
          const secondRuleId = applied.receipts[1]?.ruleId;
          if (!firstRuleId || !secondRuleId) throw new Error('Expected both committed conditional format IDs');
          expect(firstRuleId).not.toBe(secondRuleId);
          const [firstRules, secondRules] = rules();
          expect(firstRules.find(({ range }) => range === 'A1:A5')?.id).toBe(firstRuleId);
          expect(secondRules.find(({ range }) => range === 'C1:C5')?.id).toBe(secondRuleId);
          expect(await api.readConditionalFormats({ sheetId: first.sheetId })).toEqual({ ok: true, version: workbook.version(), rules: firstRules });
          expect(await api.readConditionalFormats({ sheetId: second.sheetId })).toEqual({ ok: true, version: workbook.version(), rules: secondRules });

          expect(await apply({ expectVersion: await api.version(), steps: [
            { op: 'removeConditionalFormat', sheetId: first.sheetId, ruleId: firstRuleId },
          ] })).toMatchObject({ ok: true, applied: true });
          expect(rules()).toEqual([before[0], secondRules]);
          expect(await api.readConditionalFormats({ sheetId: first.sheetId })).toEqual({ ok: true, version: workbook.version(), rules: before[0] });
        } finally {
          view.unmount();
          opening.mockRestore();
          open?.mockRestore();
        }
      }, 30_000);
    }
  }

  it('uses the worker catalog for format targets and name scopes after a sheet is removed', async () => {
    const session = await createTestWorkbookSession(await hostProposalWorkbook());
    try {
      let seq = 0;
      expect(await session.submit({ ...session.commandIdentity, seq: ++seq, basis: session.confirmedBasis,
        kind: 'applyOps', payload: { args: [[{ type: 'removeSheet', index: 0 }]] } })).toMatchObject({ status: 'applied' });
      const run = async (step: XlsxEditStep, sheetId = 'sheet:1', before: XlsxEditStep[] = []) => {
        const request = { expectVersion: await session.call.version(), steps: [...before, step] };
        const preview = await session.call.validateEdits(request);
        const expected = sheetId === 'sheet:1'
          ? { ok: true, previews: [{ stepIndex: 0, target: { sheetId } }] }
          : { ok: false, failure: { code: 'missing-target', stepIndex: before.length, target: { sheetId } } };
        expect(preview).toMatchObject(expected);
        const status = await session.submit({ ...session.commandIdentity, seq: ++seq, basis: session.confirmedBasis,
          kind: 'applyEdits', payload: { args: [request] } });
        if (!preview.ok) expect(status.result).toEqual(preview);
        else expect(status.result).toMatchObject({ ok: true, applied: true, receipts: [{ target: { sheetId } }] });
        return status.result as XlsxEditResult | undefined;
      };
      const target = { sheetId: 'sheet:1', range: { kind: 'a1', a1: 'A1' } } as const;
      const add = { op: 'addConditionalFormat', target, rule: { type: 'expression', formulas: ['1'], format: {} } } satisfies XlsxEditStep;
      const set = { op: 'setDefinedName', name: 'BatchRate', scope: target.sheetId, refersTo: '1' } satisfies XlsxEditStep;
      const del = { op: 'deleteDefinedName', name: set.name, scope: target.sheetId } satisfies XlsxEditStep;
      const added = await run(add);
      const ruleId = added?.ok ? added.receipts[0]?.ruleId : undefined;
      if (!ruleId) throw new Error('Expected committed conditional format id');
      const remove = { op: 'removeConditionalFormat', sheetId: target.sheetId, ruleId } satisfies XlsxEditStep;
      await run(remove);
      await run(set);
      await run(del);
      await run({ ...add, target: { ...target, sheetId: 'sheet:0' } }, 'sheet:0', [
        { op: 'setCellInputs', target, inputs: [['unchanged on refusal']] },
      ]);
      await run({ ...remove, sheetId: 'sheet:0' }, 'sheet:0');
      await run({ ...set, scope: 'sheet:0' }, 'sheet:0');
      await run({ ...del, scope: 'sheet:0' }, 'sheet:0');
    } finally { await session.dispose(); }
  });

  it('replicates format and name batches submitted through a collaborative worker', async () => {
    const bytes = await hostProposalWorkbook();
    const left = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 9301 });
    const right = await createTestWorkbookSession(bytes, undefined, { collaborative: true, clientId: 9302 });
    try {
      if (!left.replica || !right.replica) throw new Error('Expected two replicas');
      const source = left.replica.async;
      const peer = right.replica.async;
      const sync = async () => {
        const vector = await peer.encodeStateVector();
        await peer.applyUpdate(await source.encodeStateAsUpdate(vector));
      };
      const catalog = await left.call.readCells({ ranges: [] });
      if (!catalog.ok || !catalog.sheets[1]) throw new Error('Expected a second sheet');
      const { sheetId } = catalog.sheets[1];
      let seq = 0;
      const commit = async (step: XlsxEditStep) => {
        const request = { expectVersion: await left.call.version(), steps: [step] };
        expect(await left.call.validateEdits(request)).toMatchObject({ ok: true, wouldApply: true });
        const status = await left.submit({ ...left.commandIdentity, seq: ++seq, basis: left.confirmedBasis,
          kind: 'applyEdits', payload: { args: [request] } });
        const result = status.result as XlsxEditResult | undefined;
        if (!result?.ok || !result.applied) throw new Error('Expected a committed worker batch');
        await sync();
        return result;
      };
      const countPeerRules = async () => {
        const workbook = openWorkbook(new Uint8Array(await right.call.save()));
        try { return workbook.conditionalFormats(1).length; }
        finally { workbook.dispose(); }
      };
      const added = await commit({
        op: 'addConditionalFormat', target: { sheetId, range: { kind: 'a1', a1: 'A1' } },
        rule: { type: 'expression', formulas: ['1'], format: { bold: true } },
      });
      const ruleId = added.receipts[0]?.ruleId;
      if (!ruleId) throw new Error('Expected the replicated rule ID');
      expect(await countPeerRules()).toBe(1);
      await commit({ op: 'removeConditionalFormat', sheetId, ruleId });
      expect(await countPeerRules()).toBe(0);
      await commit({ op: 'setDefinedName', name: 'BatchRate', refersTo: '7', scope: sheetId });
      expect((await right.call.listDefinedNames({ scope: 1 })).items.map(({ name }) => name)).toContain('BatchRate');
      await commit({ op: 'deleteDefinedName', name: 'BatchRate', scope: sheetId });
      expect((await right.call.listDefinedNames({ scope: 1 })).items).toHaveLength(0);
      expect(await left.submit({ ...left.commandIdentity, seq: ++seq, basis: left.confirmedBasis,
        kind: 'undo', payload: { args: [] } })).toMatchObject({ status: 'applied' });
      await sync();
      expect((await right.call.listDefinedNames({ scope: 1 })).items.map(({ name }) => name)).toContain('BatchRate');
    } finally {
      await left.dispose();
      await right.dispose();
    }
  }, 30_000);

  it('opens an ArrayBuffer once across rerenders', async () => {
    const file = plain.bytes.slice().buffer;
    const ready: unknown[] = [];
    const mounted = readySignal<unknown>();
    const onReady = (api: unknown) => { ready.push(api); mounted.onReady(api); };
    const view = render(<XlsxEditor experimentalWorkerOpen={false} file={file} onReady={onReady} />);
    await mounted.ready();
    expect(ready).toHaveLength(1);
    view.rerender(<XlsxEditor experimentalWorkerOpen={false} file={file} onReady={onReady} className="updated" />);
    await act(async () => {});
    expect(ready).toHaveLength(1);
    const api = ready[0] as import('./worker/createAsyncEditorApi').XlsxAsyncEditorApi;
    expect(await api.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } }] })).toMatchObject({ ok: true });
  });

  it('uses formatLocale for typing in the in-thread editor', async () => {
    let api!: XlsxAsyncEditorApi;
    const mounted = readySignal<XlsxAsyncEditorApi>();
    const view = render(<XlsxEditor experimentalWorkerOpen={false} formatLocale="de-DE" file={plain.bytes}
      onReady={(value) => { api = value; mounted.onReady(value); }} />);
    await mounted.ready();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const editor = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
    fireEvent.change(editor, { target: { value: '80,5' } });
    fireEvent.keyDown(editor, { key: 'Enter' });
    await waitFor(async () => {
      const result = await api.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } }] });
      expect(result).toMatchObject({ ok: true, ranges: [{ cells: [[{ value: { kind: 'number', value: 80.5 } }]] }] });
    });
    const nameBox = view.getByTestId('xlsx-name-box');
    fireEvent.change(nameBox, { target: { value: 'A1' } });
    fireEvent.keyDown(nameBox, { key: 'Enter' });
    await waitFor(() => expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('80,5'));
  });

  it('uses formulaLocale for typing and showing formulas in the in-thread editor', async () => {
    let api!: XlsxAsyncEditorApi;
    const mounted = readySignal<XlsxAsyncEditorApi>();
    const view = render(<XlsxEditor experimentalWorkerOpen={false} formulaLocale="nl" file={plain.bytes}
      onReady={(value) => { api = value; mounted.onReady(value); }} />);
    await mounted.ready();
    fireEvent.keyDown(view.getByTestId('xlsx-scroll'), { key: 'F2' });
    const editor = await waitFor(() => view.getByTestId('xlsx-cell-editor') as HTMLInputElement);
    fireEvent.change(editor, { target: { value: '=SOM(1,5;2)' } });
    fireEvent.keyDown(editor, { key: 'Enter' });
    await waitFor(async () => {
      const result = await api.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1' } }] });
      expect(result).toMatchObject({ ok: true,
        ranges: [{ cells: [[{ value: { kind: 'number', value: 3.5 }, formula: 'SUM(1.5,2)' }]] }] });
    });
    const nameBox = view.getByTestId('xlsx-name-box');
    fireEvent.change(nameBox, { target: { value: 'A1' } });
    fireEvent.keyDown(nameBox, { key: 'Enter' });
    await waitFor(() => expect((view.getByTestId('xlsx-formula-input') as HTMLInputElement).value).toBe('=SOM(1,5;2)'));
  });

  it('reads conditions in formulaLocale from opening on in the in-thread editor', async () => {
    const book = openWorkbook(plain.bytes.slice());
    book.editCell(0, 19, 0, '2');
    book.editCell(0, 19, 1, '=COUNTIF(A20,">0,5")');
    const bytes = book.save();
    book.dispose();
    for (const [formulaLocale, displayText] of [['nl', '1'], [undefined, '0']] as const) {
      let api!: XlsxAsyncEditorApi;
      const mounted = readySignal<XlsxAsyncEditorApi>();
      const view = render(<XlsxEditor experimentalWorkerOpen={false} formulaLocale={formulaLocale} file={bytes}
        onReady={(value) => { api = value; mounted.onReady(value); }} />);
      await mounted.ready();
      expect(await api.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B20' } }] }))
        .toMatchObject({ ok: true, ranges: [{ cells: [[{ displayText }]] }] });
      view.unmount();
    }
  });

  it('reports remote document changes to onChange and onDocumentChange once, like the worker route', async () => {
    type Api = import('./worker/createAsyncEditorApi').XlsxAsyncEditorApi;
    let source!: Api;
    let target!: Api;
    const sourceMounted = readySignal<Api>();
    const targetMounted = readySignal<Api>();
    const sourceVersions: string[] = [];
    const targetVersions: string[] = [];
    let sourceChanges = 0;
    let targetChanges = 0;
    const first = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes}
      collaboration={{ clientId: 101 }} onReady={(api) => { source = api; sourceMounted.onReady(api); }}
      onChange={() => sourceChanges++} onDocumentChange={({ version }) => sourceVersions.push(version)} />);
    const second = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes}
      collaboration={{ clientId: 202 }} onReady={(api) => { target = api; targetMounted.onReady(api); }}
      onChange={() => targetChanges++} onDocumentChange={({ version }) => targetVersions.push(version)} />);
    await Promise.all([sourceMounted.ready(), targetMounted.ready()]);
    const before = await target.version();
    const vector = await target.collaboration!.encodeStateVector();
    await act(async () => {
      await source.applyEdits({ expectVersion: await source.version(), steps: [{ op: 'setCellInputs',
        target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B3' } }, inputs: [['remote edit']] }] });
    });
    const update = await source.collaboration!.encodeStateAsUpdate(vector);
    await act(async () => { await target.collaboration!.applyUpdate(update); });
    const version = await target.version();
    expect(version).not.toBe(before);
    expect(targetVersions).toEqual([version]);
    expect(sourceVersions).toEqual([await source.version()]);
    expect(sourceChanges).toBe(1);
    expect(targetChanges).toBe(1);
    await act(async () => { await target.collaboration!.applyUpdate(update); });
    expect(targetVersions).toEqual([version]);
    expect(targetChanges).toBe(1);
    await act(async () => {
      await target.applyEdits({ expectVersion: version, steps: [{ op: 'setCellInputs',
        target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B4' } }, inputs: [['local edit']] }] });
    });
    expect(targetVersions).toEqual([version, await target.version()]);
    expect(targetChanges).toBe(2);
    first.unmount();
    second.unmount();
  });

  it('reports a whole-document remote update into a pristine replica to onChange once', async () => {
    type Api = import('./worker/createAsyncEditorApi').XlsxAsyncEditorApi;
    let source!: Api;
    let target!: Api;
    const sourceMounted = readySignal<Api>();
    const targetMounted = readySignal<Api>();
    const targetVersions: string[] = [];
    let targetChanges = 0;
    const first = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes}
      collaboration={{ clientId: 303 }} onReady={(api) => { source = api; sourceMounted.onReady(api); }} />);
    const second = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes}
      collaboration={{ clientId: 404 }} onReady={(api) => { target = api; targetMounted.onReady(api); }}
      onChange={() => targetChanges++} onDocumentChange={({ version }) => targetVersions.push(version)} />);
    await Promise.all([sourceMounted.ready(), targetMounted.ready()]);
    const before = await target.version();
    await act(async () => {
      await source.applyEdits({ expectVersion: await source.version(), steps: [{ op: 'setCellInputs',
        target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B3' } }, inputs: [['remote edit']] }] });
    });
    const update = await source.collaboration!.encodeStateAsUpdate();
    await act(async () => { await target.collaboration!.applyUpdate(update); });
    const version = await target.version();
    expect(version).not.toBe(before);
    expect(targetVersions).toEqual([version]);
    expect(targetChanges).toBe(1);
    await act(async () => {
      await target.applyEdits({ expectVersion: version, steps: [{ op: 'setCellInputs',
        target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B4' } }, inputs: [['local edit']] }] });
    });
    expect(targetVersions).toEqual([version, await target.version()]);
    expect(targetChanges).toBe(2);
    first.unmount();
    second.unmount();
  });

  it('reports the committed version with onChange', async () => {
    let api!: import('./worker/createAsyncEditorApi').XlsxAsyncEditorApi;
    const mounted = readySignal<typeof api>();
    const versions: string[] = [];
    let changes = 0;
    const view = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes}
      onReady={(value) => { api = value; mounted.onReady(value); }} onChange={() => changes++}
      onDocumentChange={(change) => versions.push(change.version)} />);
    await mounted.ready();
    await act(async () => {
      await api.applyEdits({ expectVersion: await api.version(), steps: [{ op: 'setCellInputs',
        target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B3' } }, inputs: [['host edit']] }] });
    });
    expect(changes).toBe(1);
    expect(versions).toEqual([await api.version()]);
    view.unmount();
  });

  const autosaveEditor = async (backend: 'worker' | 'in-thread') => {
    let api!: XlsxAsyncEditorApi;
    const saved = mock((_bytes: Uint8Array) => {});
    const states: import('@betteroffice/shared/autosave/autosave').AutosaveState[] = [];
    const sizes: number[] = [];
    const file = await hostProposalWorkbook([{ name: 'Autosave' }]);
    const onReady = (value: XlsxAsyncEditorApi) => { api = value; };
    const open = backend === 'worker' ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation((source, options) =>
      createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options)) : null;
    const onSaveState: XlsxAsyncEditorProps['onSaveState'] = (state, info) => {
      states.push(state);
      if (state === 'saved') sizes.push(info.bytes ?? 0);
    };
    const editor = (autosave: XlsxAsyncEditorProps['autosave']) => {
      const props = { file, defaultFonts: false, autosave, onSave: saved, onReady, onSaveState };
      return backend === 'worker' ? <XlsxWorkerEditor {...props} backend="peerless" />
        : <XlsxEditor {...props} experimentalWorkerOpen={false} />;
    };
    const view = render(editor(undefined));
    await waitFor(() => expect(api).toBeDefined(), MOUNTED);
    const edit = () => act(async () => {
      await api.applyEdits({ expectVersion: await api.version(), steps: [{ op: 'setCellInputs',
        target: { sheetId: 'sheet:0', range: { kind: 'a1', a1: 'B3' } }, inputs: [['autosaved']] }] });
    });
    const close = () => { view.unmount(); open?.mockRestore(); };
    return { view, editor, edit, close, saved, states, sizes };
  };

  it('autosaves once when enabled after the workbook is ready', async () => {
    const { view, editor, edit, close, saved, states, sizes } = await autosaveEditor('worker');
    try {
      expect(states).toEqual([]);
      view.rerender(editor({ idleMs: 20, maxMs: 5_000 }));
      await edit();
      await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 20_000 });
      const bytes = saved.mock.calls[0]![0];
      expect(bytes.byteLength).toBeGreaterThan(0);
      expect(sizes).toEqual([bytes.byteLength]);
      await new Promise((resolve) => setTimeout(resolve, 200));
      expect(saved).toHaveBeenCalledTimes(1);
      expect(states).toEqual(['idle', 'dirty', 'saving', 'saved']);
    } finally {
      close();
    }
  }, 40_000);

  it('autosaves an edit made before autosave was enabled', async () => {
    const { view, editor, edit, close, saved, states } = await autosaveEditor('worker');
    try {
      await edit();
      view.rerender(editor({ idleMs: 20, maxMs: 5_000 }));
      expect(states).toEqual(['idle', 'dirty']);
      await waitFor(() => expect(saved).toHaveBeenCalledTimes(1), { timeout: 20_000 });
    } finally {
      close();
    }
  }, 40_000);

  it('leaves autosave to the worker editor', async () => {
    const { view, editor, edit, close, saved, states } = await autosaveEditor('in-thread');
    try {
      view.rerender(editor({ idleMs: 20, maxMs: 5_000 }));
      await edit();
      await new Promise((resolve) => setTimeout(resolve, 200));
      expect(saved).not.toHaveBeenCalled();
      expect(states).toEqual([]);
    } finally {
      close();
    }
  }, 40_000);

  for (const [initialZoom, scale] of [[2, 2], [0, 0.1], [99, 5], [NaN, 1]] as const) {
    it(`uses initial zoom ${initialZoom} and merges root style`, async () => {
      let api!: import('./worker/createAsyncEditorApi').XlsxAsyncEditorApi;
      const mounted = readySignal<typeof api>();
      const onReady = (value: typeof api) => { api = value; mounted.onReady(value); };
      const element = (zoom: number) => <XlsxEditor experimentalWorkerOpen={false} file={plain.bytes}
        initialZoom={zoom} style={{ height: 345, background: 'red' }} onReady={onReady} />;
      const view = render(element(initialZoom));
      await mounted.ready();
      expect(api.commands.getState('zoom').value).toBe(scale);
      expect((view.container.firstElementChild as HTMLElement).style.height).toBe('345px');
      view.rerender(element(3));
      expect(api.commands.getState('zoom').value).toBe(scale);
    });
  }

  for (const [callback, downloadOnSave, downloads] of [
    [true, undefined, 0], [false, undefined, 1], [true, true, 1], [false, false, 0],
  ] as const) {
    it(`delivers command saves with callback=${callback} download=${downloadOnSave}`, async () => {
      let api!: import('./worker/createAsyncEditorApi').XlsxAsyncEditorApi;
      const mounted = readySignal<typeof api>();
      const saves: Uint8Array[] = [];
      const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
      try {
        render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes} downloadOnSave={downloadOnSave}
          onSave={callback ? (bytes) => saves.push(bytes) : undefined}
          onReady={(value) => { api = value; mounted.onReady(value); }} />);
        await mounted.ready();
        await act(async () => { expect(await api.commands.execute('save', null)).toMatchObject({ ok: true }); });
        expect(saves).toHaveLength(callback ? 1 : 0);
        expect(click).toHaveBeenCalledTimes(downloads);
      } finally { click.mockRestore(); }
    });
  }
});

it('in-thread renders the supplied loading indicator while opening a file', async () => {
  let ready = false;
  const view = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes}
    loadingIndicator={<span>Opening in thread</span>} onReady={() => { ready = true; }} />);
  expect(view.queryByText('Opening in thread')).not.toBeNull();
  await waitFor(() => expect(ready).toBe(true), MOUNTED);
  expect(view.queryByText('Opening in thread')).toBeNull();
});

it('pins the editor root to ltr', async () => {
  const view = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes} onReady={() => {}} />);
  await waitFor(() => expect(view.getByTestId('xlsx-name-box')).toBeDefined(), MOUNTED);
  expect((view.container.firstElementChild as HTMLElement).getAttribute('dir')).toBe('ltr');
});

it('async host save calls the latest onSave once without a request or download', async () => {
  let api!: import('./worker/createAsyncEditorApi').XlsxAsyncEditorApi;
  const mounted = readySignal<typeof api>();
  const ready = (value: typeof api) => { api = value; mounted.onReady(value); };
  const first: Uint8Array[] = [];
  const latest: Uint8Array[] = [];
  const click = spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
  const request = () => { throw new Error('Host save must bypass the request'); };
  try {
    const view = render(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes} onReady={ready}
      onSave={(bytes) => first.push(bytes)} onSaveRequest={request} downloadOnSave />);
    await mounted.ready();
    view.rerender(<XlsxEditor experimentalWorkerOpen={false} file={plain.bytes} onReady={ready}
      onSave={(bytes) => latest.push(bytes)} onSaveRequest={request} downloadOnSave />);
    let bytes!: Uint8Array;
    await act(async () => { bytes = await api.save(); });
    expect(first).toHaveLength(0);
    expect(latest).toEqual([bytes]);
    expect(latest[0]).toBe(bytes);
    expect(click).not.toHaveBeenCalled();
  } finally { click.mockRestore(); }
});

describe('selection actions across hidden rows', () => {
  const header = ['Item', 'Team', 'Units'];
  const pen = ['pen', 'X', '-5'];
  const ink = ['ink', 'Y', '2'];
  const pad = ['pad', 'X', '8'];
  const box = ['box', 'X', '9'];
  const original = [header, pen, ink, pad, box];
  const empty = ['', '', ''];
  const actions = ['deleteRows', 'Delete', 'Backspace'] as const;
  type ClipboardAction = 'copy' | 'cut' | 'copy and paste';
  type Action = typeof actions[number] | ClipboardAction | 'paste elsewhere' | 'bold' | 'fill' | 'hidden only' | 'switch';
  type Mode = 'sheet' | 'table' | 'manual' | 'visible' | 'outside' | 'hand inside';

  async function workbook(mode: Mode, secondSheet = false) {
    const zip = await JSZip.loadAsync(await hostProposalWorkbook());
    const ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const data = original.map((row, i) => {
      const n = i + 1;
      const hidden = n === 3 && mode !== 'visible' ? ' hidden="1"' : '';
      const cells = row.map((value, col) => {
        const a1 = 'ABC'[col] + String(n);
        return col === 2 && i > 0 ? `<c r="${a1}"><v>${value}</v></c>`
          : `<c r="${a1}" t="inlineStr"><is><t>${value}</t></is></c>`;
      });
      const formulas = '<c r="E1"><f>A2</f><v>0</v></c><c r="F1"><f>A3</f><v>0</v></c><c r="G1"><f>SUM(C2:C4)</f><v>5</v></c>';
      return `<row r="${n}"${hidden}>${cells.join('')}${i === 0 ? formulas : ''}</row>`;
    }).join('');
    if (secondSheet) zip.file('xl/worksheets/sheet2.xml', `<worksheet xmlns="${ns}">
      <sheetData>${data.replace(' hidden="1"', '')}</sheetData><autoFilter ref="A1:C5"/></worksheet>`);
    const filter = '<autoFilter ref="A1:C5"><filterColumn colId="1"><filters><filter val="X"/></filters></filterColumn></autoFilter>';
    const table = mode === 'table';
    const beside = table || mode === 'outside';
    const sheetFilter = mode === 'manual' ? '' : beside ? filter.replace('A1:C5', 'H5:J8')
      : mode === 'hand inside' || mode === 'visible' ? '<autoFilter ref="A1:C5"/>' : filter;
    if (table) {
      const types = await zip.file('[Content_Types].xml')!.async('string');
      zip.file('[Content_Types].xml', types.replace('</Types>',
        '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>'));
      zip.file('xl/worksheets/_rels/sheet1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="${rels}/table" Target="../tables/table1.xml"/></Relationships>`);
      zip.file('xl/tables/table1.xml', `<table xmlns="${ns}" id="1" name="Orders" displayName="Orders" ref="A1:C5" headerRowCount="1" totalsRowShown="0">
        ${filter}<tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Team"/>
        <tableColumn id="3" name="Units"/></tableColumns></table>`);
    }
    zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${ns}" xmlns:r="${rels}">
      ${mode === 'sheet' || beside ? '<sheetPr filterMode="1"/>' : ''}
      <sheetData>${data}${beside ? '<row r="7" hidden="1"><c r="I7" t="inlineStr"><is><t>Y</t></is></c></row>' : ''}</sheetData>${sheetFilter}
      ${table ? '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' : ''}</worksheet>`);
    return zip.generateAsync({ type: 'uint8array' });
  }

  const values = (book: WorkbookHandle) => book.rangeCells(0, 'A1:C5').map((row) => row.map((cell) => cell.input));
  const formulas = (book: WorkbookHandle) => book.rangeCells(0, 'E1:F1')[0].map((cell) => cell.input);

  async function selectWorkerRange(grid: HTMLElement, session: xlsx.WorkbookSession, mode: Mode, focus: CellAddr) {
    const anchor = { row: 1, col: 0 };
    const move = async (key: string, row: number, col: number, shiftKey = true) => {
      fireEvent.keyDown(grid, { key, shiftKey });
      await waitFor(() => expect(session.selection?.range).toEqual({ kind: 'rowCol', start: anchor, end: { row, col } }), MOUNTED);
    };
    await move('ArrowDown', 1, 0, false);
    if (focus.row !== anchor.row) {
      if (mode === 'visible') await move('ArrowDown', 2, 0);
      await move('ArrowDown', focus.row, 0);
    }
    await move('ArrowRight', focus.row, 1);
    await move('ArrowRight', focus.row, focus.col);
  }

  async function checkClipboard(grid: HTMLElement, handle: WorkbookHandle, action: ClipboardAction, worker: boolean, commits?: CellAddr[]) {
    const clipboard = gatedClipboard();
    const capture = spyOn(CellClipboard.prototype, 'capture');
    const editCells = spyOn(handle, 'editCells');
    const applyEdits = spyOn(handle, 'applyEdits');
    const source = [pen, ink, pad];
    const before = handle.rangeCells(0, 'A2:C4');
    try {
      clipboard.release();
      fireEvent.keyDown(grid, { key: action === 'cut' ? 'x' : 'c', ctrlKey: true });
      if (action === 'cut') await waitFor(() => expect(editCells).toHaveBeenCalledTimes(1), MOUNTED);
      else await waitFor(() => expect(capture).toHaveBeenCalledTimes(1), MOUNTED);
      expect(clipboard.state.items).toHaveLength(1);
      const text = await navigator.clipboard.readText();
      expect(text).toBe("pen\tX\t'-5\r\nink\tY\t2\r\npad\tX\t8");
      const item = clipboard.state.items[0]!;
      const html = item.types.includes('text/html') ? await (await item.getType('text/html')).text() : '';
      if (action === 'cut') {
        if (worker) expect(capture.mock.calls[0]?.[1]).toMatchObject({ cut: false, cleared: true });
        else expect(capture).not.toHaveBeenCalled();
        const cleared = source.flatMap((row, i) => row.map((_, col) => ({ row: i + 1, col, input: '' })));
        expect(editCells.mock.calls).toEqual([[0, cleared]]);
        if (commits) expect(commits).toEqual(cleared.map(({ row, col }) => ({ row, col })));
        expect(values(handle)).toEqual([header, empty, empty, empty, box]);
        if (worker) {
          pasteCells(fireEvent, grid, text, html);
          await waitFor(() => expect(editCells).toHaveBeenCalledTimes(2), MOUNTED);
          const result = handle.readCells({ ranges: ['C2', 'G1'].map((a1) => ({ sheetId: 'sheet:0', range: { kind: 'a1', a1 } })) });
          if (!result.ok) throw new Error(result.failure.message);
          expect(result.ranges.map(({ cells }) => cells[0][0].value)).toEqual([
            { kind: 'number', value: -5 }, { kind: 'number', value: 5 },
          ]);
        }
        return;
      }
      const [token, captured, marked] = capture.mock.calls[0]!;
      expect(marked).toBe(true);
      expect(captured.range).toEqual({ top: 1, bottom: 3, left: 0, right: 2 });
      expect(captured.cells.map((row) => row.map((cell) => cell.input))).toEqual(source);
      expect(html).toBe(`<table data-betteroffice-clipboard="${token.marker}">` +
        "<tr><td>pen</td><td>X</td><td>'-5</td></tr><tr><td>ink</td><td>Y</td><td>2</td></tr>" +
        '<tr><td>pad</td><td>X</td><td>8</td></tr></table>');
      expect(editCells).not.toHaveBeenCalled();
      expect(handle.historyState().undoDepth).toBe(0);
      if (action === 'copy and paste') {
        if (worker) pasteCells(fireEvent, grid, text, html);
        else fireEvent.keyDown(grid, { key: 'v', ctrlKey: true });
        await waitFor(() => expect(applyEdits).toHaveBeenCalledTimes(1), MOUNTED);
        const area = { sheetId: handle.sheetInfo().sheetIds[0],
          range: { kind: 'rowCol' as const, start: { row: 1, col: 0 }, end: { row: 3, col: 2 } } };
        expect(applyEdits.mock.calls[0][0].steps).toEqual([{ op: 'copyRange', source: area, target: area }]);
        expect(editCells).not.toHaveBeenCalled();
      }
      expect(handle.rangeCells(0, 'A2:C4')).toEqual(before);
      expect(values(handle)).toEqual(original);
    } finally {
      applyEdits.mockRestore();
      editCells.mockRestore();
      capture.mockRestore();
      clipboard.restore();
    }
  }

  async function exercise(worker: boolean, mode: Mode, action: Action, gate = false,
    change?: 'text' | 'format' | 'plugin' | 'clock' | 'pinned clock' | 'plain') {
    let file = await workbook(mode, action === 'switch');
    if (action === 'paste elsewhere') {
      const source = openWorkbook(file);
      try {
        if (change !== 'format') source.patchRangeStyle(0, 'A2', { bold: true });
        if (change === 'pinned clock') source.editCell(0, 3, 0, '=TODAY()');
        if (change === 'clock') {
          source.editCell(0, 3, 0, '=TODAY()');
          source.applyOps([{ type: 'addConditionalFormat', sheet: 0, kind: 'expression',
            range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } },
            formulas: ['TODAY()>0'], format: { fill: '#26AB4C' } }]);
        }
        if (mode !== 'table') source.applyOps([{ type: 'mergeCells', sheet: 0,
          range: { start: { row: 1, col: 1 }, end: { row: 1, col: 2 } } }]);
        file = source.save();
      } finally { source.dispose(); }
    }
    const filtered = mode === 'sheet' || mode === 'table' || mode === 'hand inside';
    const deleting = action === 'deleteRows';
    const clearing = action === 'Delete' || action === 'Backspace';
    const rows = filtered ? [1, 3] : [1, 2, 3];
    const edits = rows.flatMap((row) => [0, 1, 2].map((col) => ({ row, col, input: '' })));
    const ops = (filtered ? [[3, 1], [1, 1]] : [[1, 3]]).map(([at, count]) =>
      ({ type: 'deleteRows', sheet: 0, at, count }));
    const expected = deleting ? [header, ...(filtered ? [ink, box, empty] : [box, empty, empty]), empty]
      : clearing ? [header, empty, filtered ? ink : empty, empty, box]
      : action === 'fill' ? [header, pen, pen, pen, box] : original;
    const afterFormulas = ['=A2', '=A3'];
    if (deleting) {
      const reference = openWorkbook(file);
      try {
        reference.applyOps([{ type: 'deleteRows', sheet: 0, at: 1, count: filtered ? 1 : 3 }]);
        afterFormulas[0] = formulas(reference)[0];
        afterFormulas[1] = filtered ? '=A2' : formulas(reference)[1];
      } finally { reference.dispose(); }
    }
    const fixture = action === 'fill' ? fixtureFrom(file) : undefined;

    const create = workbookLoader.openWorkbook;
    let handle!: WorkbookHandle;
    const opening = spyOn(workbookLoader, 'openWorkbook').mockImplementation((...args) => {
      handle = create(...args);
      return handle;
    });
    let session!: Awaited<ReturnType<typeof createTestWorkbookSession>>;
    const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(async (source, options) => {
      session = await createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), undefined, options);
      return session;
    }) : null;
    const commits: CellAddr[] = [];
    let loaded = false;
    const plugins = gate ? [defineXlsxPlugin({
      id: 'selection', createState: () => null,
      onEvent(_context, event) { if (event.type === 'load') loaded = true; },
      beforeCellCommit(_context, { row, col }) {
        commits.push({ row, col });
        if (change === 'plugin' && row === 5 && col === 0) return { action: 'replace', input: 'replaced' };
        return { action: 'accept' };
      },
    })] : undefined;
    const props = { file, plugins, defaultFonts: false, showSheetHeaders: false, fillHandle: true };
    const ready = readySignal<XlsxEditorApi | XlsxAsyncEditorApi>();
    const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" onReady={ready.onReady} />
      : <XlsxEditor {...props} legacySyncApi experimentalWorkerOpen={false} onReady={ready.onReady} />);
    try {
      const api = await ready.ready();
      if (gate) await waitFor(() => expect(loaded).toBe(true), MOUNTED);
      const grid = view.getByTestId('xlsx-scroll');
      if (action === 'hidden only' || action === 'switch') {
        const switching = action === 'switch';
        if (switching) {
          Object.defineProperty(grid, 'clientWidth', { value: 0 });
          fireEvent.click(view.getByRole('tab', { name: 'Other' }));
          await waitFor(() => expect(handle.sheetInfo().activeSheet).toBe(1), MOUNTED);
        }
        const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
        fireEvent.change(name, { target: { value: 'A3' } });
        fireEvent.keyDown(name, { key: 'Enter' });
        if (worker) await waitFor(() => expect(session.selection?.activeCell).toMatchObject({ row: 2, col: 0 }), MOUNTED);
        else await waitFor(() => expect(name.value).toBe('A3'), MOUNTED);
        const applyOps = spyOn(handle, 'applyOps');
        const editCells = spyOn(handle, 'editCells');
        const status = switching ? 'executed' : 'noop';
        const execute = async (id: 'clearContents' | 'deleteRows') => {
          await act(async () => { expect(await api.commands.execute(id, null)).toEqual({ ok: true, status }); });
        };
        if (worker) await execute('clearContents');
        else fireEvent.keyDown(grid, { key: 'Delete' });
        await execute('deleteRows');
        expect(editCells.mock.calls).toEqual(switching ? [[1, [{ row: 2, col: 0, input: '' }]]] : []);
        expect(applyOps.mock.calls).toEqual(switching ? [[[{ type: 'deleteRows', sheet: 1, at: 2, count: 1 }]]] : []);
        expect(handle.historyState().undoDepth).toBe(switching ? 2 : 0);
        expect(values(handle)).toEqual(original);
        return;
      }
      const anchor = { row: 1, col: 0 };
      const focus = { row: action === 'fill' ? 1 : 3, col: 2 };
      if (worker) {
        await selectWorkerRange(grid, session, mode, focus);
      } else {
        await act(async () => { expect((api as XlsxEditorApi).selectCells(0, { anchor, focus })).toBe(true); });
      }
      if (action === 'copy' || action === 'cut' || action === 'copy and paste') {
        await checkClipboard(grid, handle, action, worker, gate ? commits : undefined);
        return;
      }
      if (action === 'paste elsewhere') {
        const clipboard = gatedClipboard();
        const capture = spyOn(CellClipboard.prototype, 'capture');
        const batch = spyOn(handle, 'applyEdits');
        try {
          clipboard.release();
          if (change === 'pinned clock') {
            const context = { nowSerial: 45_000.75, randSeed: 42 };
            await act(async () => {
              if ('setCalculationContext' in api) await api.setCalculationContext(context);
              else handle.setCalculationContext(context);
            });
          }
          fireEvent.keyDown(grid, { key: 'c', ctrlKey: true });
          await waitFor(() => expect(capture).toHaveBeenCalledTimes(1), MOUNTED);
          // formats and merged cells leave the text other programs get as it is
          const covered = handle.cell(0, 1, 2).input && "'-5";
          const first = handle.cell(0, 3, 0).input;
          expect(await navigator.clipboard.readText()).toBe(`pen\tX\t${covered}\r\nink\tY\t2\r\n${first}\tX\t8`);
          if (change === 'format' || change === 'text') {
            const target = { sheetId: handle.sheetInfo().sheetIds[0], range: { kind: 'a1' as const, a1: 'A2' } };
            await act(async () => {
              expect(await api.applyEdits({ expectVersion: handle.version(), steps: [change === 'format'
                ? { op: 'patchStyle', target, patch: { bold: true } }
                : { op: 'setCellInputs', target, inputs: [['changed']] }] })).toMatchObject({ ok: true, applied: true });
            });
            batch.mockClear();
          }
          const depth = handle.historyState().undoDepth;
          const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
          fireEvent.change(name, { target: { value: 'A6' } });
          fireEvent.keyDown(name, { key: 'Enter' });
          await waitFor(() => expect(worker ? session.selection?.activeCell?.row : name.value).toBe(worker ? 5 : 'A6'), MOUNTED);
          const html = await (await clipboard.state.items[0].getType('text/html')).text();
          if (change === 'plain') fireEvent.keyDown(grid, { key: 'v', ctrlKey: true, shiftKey: true });
          else if (worker) pasteCells(fireEvent, grid, await navigator.clipboard.readText(), html);
          else fireEvent.keyDown(grid, { key: 'v', ctrlKey: true });
          await waitFor(() => expect(handle.cell(0, 5, 0).input).toBe(change === 'plugin' ? 'replaced' : 'pen'), MOUNTED);
          expect(handle.rangeCells(0, 'A7:C7')[0].map((cell) => cell.input)).toEqual(ink);
          if (change === 'plugin' || change === 'plain') expect(batch).not.toHaveBeenCalled();
          else {
            const step = batch.mock.calls[0][0].steps[0];
            expect(step.op).toBe('copyRange');
            if (change === 'format' || change === 'text') expect(step).toHaveProperty('expect.sourceInputs');
            else expect(step).not.toHaveProperty('expect');
          }
          if (change === 'pinned clock') {
            const read = handle.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A8' } }] });
            if (!read.ok) throw new Error(read.failure.message);
            expect(read.ranges[0].cells[0][0].value).toEqual({ kind: 'number', value: 45_000 });
          }
          if (change === 'clock') {
            const read = handle.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A8' } }] });
            if (!read.ok) throw new Error(read.failure.message);
            expect(read.ranges[0].cells[0][0].value.kind).toBe('number');
            expect(handle.displayList({ x: 0, y: 0, ...VIEWPORT }).commands.some(
              (cmd) => cmd.op === 'fillRect' && cmd.color.toUpperCase() === '#26AB4C')).toBe(true);
          }
          expect(commits.filter(({ row, col }) => row === 5 && col === 0)).toHaveLength(1);
          const formatted = mode !== 'table' && change !== 'text' && change !== 'plugin' && change !== 'plain';
          expect(handle.selectionFormatting(0, 'A6').bold).toBe(formatted);
          expect(handle.mergedRanges(0, 'B6:C6')).toHaveLength(formatted ? 1 : 0);
          expect(handle.historyState().undoDepth).toBe(depth + 1);
          await act(async () => { await api.commands.execute('undo', null); });
          expect(handle.cell(0, 5, 0).input).toBe('');
          expect(handle.selectionFormatting(0, 'A6').bold).toBe(false);
          expect(handle.mergedRanges(0, 'B6:C6')).toHaveLength(0);
        } finally {
          batch.mockRestore();
          capture.mockRestore();
          clipboard.restore();
        }
        return;
      }
      const applyOps = spyOn(handle, 'applyOps');
      const editCells = spyOn(handle, 'editCells');
      const tables = spyOn(handle, 'exportStructured');
      const command = async (id: 'undo' | 'redo' | 'deleteRows' | 'bold') => {
        await act(async () => { expect(await api.commands.execute(id, null)).toMatchObject({ ok: true, status: 'executed' }); });
      };
      if (action === 'deleteRows' || action === 'bold') await command(action);
      else if (action === 'fill') {
        const grip = await waitFor(() => view.getByTestId('xlsx-fill-handle'), MOUNTED);
        const to = pointAt(fixture!, { row: 3, col: 2 });
        fireEvent.pointerDown(grip, { button: 0, pointerId: 1, ...pointAt(fixture!, focus) });
        fireEvent.pointerMove(grip, { pointerId: 1, ...to });
        fireEvent.pointerUp(grip, { pointerId: 1, ...to });
      } else {
        fireEvent.keyDown(grid, { key: action });
      }
      await waitFor(() => expect(handle.historyState().undoDepth).toBe(1), MOUNTED);
      expect(applyOps.mock.calls).toEqual(deleting ? [[ops]] : []);
      if (worker && deleting && filtered) {
        expect(session.selection?.range).toEqual({ kind: 'rowCol', start: anchor, end: focus });
      }
      expect(editCells.mock.calls).toEqual(clearing ? [[0, edits]] : []);
      if (gate) expect(commits).toEqual(edits.map(({ row, col }) => ({ row, col })));
      if (filtered) expect(tables).toHaveBeenCalledTimes(mode === 'table' ? 1 : 0);

      const check = (book: WorkbookHandle, restored = false) => {
        expect(values(book)).toEqual(restored ? original : expected);
        if (deleting) expect(formulas(book)).toEqual(restored ? ['=A2', '=A3'] : afterFormulas);
        if (action === 'bold') expect(book.selectionFormatting(0, 'A3:C3').bold === true).toBe(!restored);
      };
      check(handle);
      await command('undo');
      check(handle, true);
      await command('redo');
      check(handle);
      let bytes!: Uint8Array;
      await act(async () => { bytes = await api.save(); });
      const saved = create(bytes);
      try { check(saved); } finally { saved.dispose(); }
    } finally {
      view.unmount();
      opening.mockRestore();
      open?.mockRestore();
    }
  }

  it('worker keeps to a subset of the selection when a second Delete rows races the first acknowledgement', async () => {
    const file = await workbook('sheet');
    const create = workbookLoader.openWorkbook;
    let handle!: WorkbookHandle;
    const opening = spyOn(workbookLoader, 'openWorkbook').mockImplementation((...args) => {
      handle = create(...args);
      return handle;
    });
    let session!: xlsx.WorkbookSession;
    let firstDelete: number | undefined;
    let hold!: (release: () => void) => void;
    const held = new Promise<() => void>((resolve) => { hold = resolve; });
    const open = spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(async (source, options) => {
      session = await createTestWorkbookSession(source instanceof Uint8Array ? source : new Uint8Array(source), (transport) => ({
        ...transport,
        listen: (listener) => transport.listen((message) => {
          const command = capturedWorkbookCommand(message);
          if (command?.kind === 'applyOps' && 'args' in command.payload && isClientMessage(message) && message.kind === 'call') {
            firstDelete ??= message.id;
          }
          listener(message);
        }),
        post(message, transfer) {
          if (isHostMessage(message) && message.kind === 'reply' && message.id === firstDelete) {
            hold(() => transport.post(message, transfer));
          } else transport.post(message, transfer);
        },
      }), options);
      return session;
    });
    const ready = readySignal<XlsxAsyncEditorApi>();
    const view = render(<XlsxWorkerEditor backend="peerless" file={file} defaultFonts={false}
      showSheetHeaders={false} onReady={ready.onReady} />);
    try {
      const api = await ready.ready();
      await selectWorkerRange(view.getByTestId('xlsx-scroll'), session, 'sheet', { row: 3, col: 2 });
      const basis = session.confirmedBasis;
      const applyOps = spyOn(handle, 'applyOps');
      const readCells = spyOn(session.call, 'readCells');
      const ops = [3, 1].map((at) => ({ type: 'deleteRows', sheet: 0, at, count: 1 }));
      await act(async () => {
        const first = api.commands.execute('deleteRows', null);
        const release = await held;
        expect(applyOps.mock.calls).toEqual([[ops]]);
        const beforeSecond = values(handle);
        expect(beforeSecond).toEqual([header, ink, box, empty, empty]);
        expect(handle.sheetInfoFor(0).autoFilter).toBe('A1:C3');

        const second = api.commands.execute('deleteRows', null);
        expect(readCells.mock.calls).toEqual([[{ ranges: [] }], [{ ranges: [] }]]);
        expect(session.confirmedBasis).toEqual(basis);
        release();
        const executed = { ok: true, status: 'executed' } as const;
        expect(await Promise.all([first, second])).toEqual([executed, executed]);
        expect(applyOps.mock.calls).toEqual([[ops], [ops]]);
        const rows = beforeSecond.map((_, index) => index + 1);
        const selected = rows.slice(1, 4);
        const secondOps = applyOps.mock.calls[1][0] as typeof ops;
        const deleted = secondOps.flatMap(({ at, count }) => rows.splice(at, count));
        expect(deleted).toEqual([4, 2]);
        for (const row of deleted) expect(selected).toContain(row);
        expect(values(handle)).toEqual([header, box, empty, empty, empty]);
      });
    } finally {
      view.unmount();
      open.mockRestore();
      opening.mockRestore();
    }
  }, 20_000);

  for (const worker of [false, true]) for (const change of ['none', 'merged after the copy', 'read-only neighbour', 'refused neighbour', 'filled neighbour', 'whole column',
    ...worker ? [] : ['another sheet under its name', 'another sheet in its place', 'its sheet replaced', 'no sheet list'] as const,
  ] as const) {
    const column = change === 'whole column';
    const asText = change === 'its sheet replaced' || change === 'no sheet list';
    const whole = change === 'none' || change === 'another sheet under its name' || change === 'another sheet in its place';
    it(`${worker ? 'worker' : 'in-thread'} copies a selected merged cell with its merge (${change})`, async () => {
      const top = column ? 0 : 9;
      const block = [{ type: 'mergeCells' as const, sheet: 0,
        range: { start: { row: top, col: 5 }, end: { row: column ? top : top + 1, col: 6 } } }];
      const source = openWorkbook(await hostProposalWorkbook());
      for (const sheet of [0, 1]) {
        source.editCell(sheet, top, 5, 'Title');
        source.patchRangeStyle(sheet, `F${top + 1}`, { bold: true });
      }
      if (column) for (const [row, col] of [[2, 1], [99, 0]]) source.editCell(0, row, col, '');
      if (change !== 'merged after the copy') source.applyOps(block);
      if (change === 'filled neighbour') source.editCell(0, 20, 6, 'Keep');
      const file = source.save();
      source.dispose();
      const create = workbookLoader.openWorkbook;
      let handle!: WorkbookHandle;
      const opening = spyOn(workbookLoader, 'openWorkbook').mockImplementation((...args) => {
        handle = create(...args);
        return handle;
      });
      let session!: Awaited<ReturnType<typeof createTestWorkbookSession>>;
      const open = worker ? spyOn(editableWorkbookSessionBackend, 'open').mockImplementation(async (bytes, options) => {
        session = await createTestWorkbookSession(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes), undefined, options);
        return session;
      }) : null;
      const capture = spyOn(CellClipboard.prototype, 'capture');
      const clipboard = gatedClipboard();
      const ready = readySignal<XlsxEditorApi | XlsxAsyncEditorApi>();
      let loaded = false;
      const free = ({ row, col }: { row: number; col: number }) => row !== 20 || col !== 6;
      const commits: string[] = [];
      const plugins = change.endsWith('neighbour') ? [defineXlsxPlugin({ id: 'neighbour', createState: () => null,
        onEvent(_context, event) { if (event.type === 'load') loaded = true; },
        ...(change === 'read-only neighbour' ? { cellEditable: (_context, ref) => free(ref) }
          : { beforeCellCommit: (_context, commit) => {
            commits.push(`${commit.row}:${commit.col}`);
            return free(commit) || change === 'filled neighbour' ? { action: 'accept' } : { action: 'refuse', message: 'Taken' };
          } }),
      })] : undefined;
      const props = { file, plugins, defaultFonts: false, showSheetHeaders: column };
      const view = render(worker ? <XlsxWorkerEditor {...props} backend="peerless" onReady={ready.onReady} />
        : <XlsxEditor {...props} legacySyncApi experimentalWorkerOpen={false} onReady={ready.onReady} />);
      try {
        const api = await ready.ready();
        if (plugins) await waitFor(() => expect(loaded).toBe(true), MOUNTED);
        clipboard.release();
        const grid = view.getByTestId('xlsx-scroll');
        const name = view.getByTestId('xlsx-name-box') as HTMLInputElement;
        const select = async (a1: string, row: number) => {
          fireEvent.change(name, { target: { value: a1 } });
          fireEvent.keyDown(name, { key: 'Enter' });
          await waitFor(() => expect(worker ? session.selection?.activeCell?.row : name.value).toBe(worker ? row : a1), MOUNTED);
        };
        if (column) {
          fireEvent.mouseDown(view.getByTestId('xlsx-column-headers').querySelector('[data-col="5"]')!);
          await waitFor(() => expect(api.commands.getState('merge').value).toMatchObject({ rows: 1_048_576 }), MOUNTED);
        } else await select('F10', 9);
        fireEvent.keyDown(grid, { key: 'c', ctrlKey: true });
        await waitFor(() => expect(capture).toHaveBeenCalledTimes(1), MOUNTED);
        const text = await navigator.clipboard.readText();
        expect(text).toBe('Title');
        if (change === 'another sheet under its name') {
          for (const [index, sheetName] of ['Archive', 'Review'].entries()) await act(async () => {
            expect(await api.applyEdits({ expectVersion: handle.version(), steps: [{ op: 'renameSheet',
              sheetId: handle.sheetInfo().sheetIds[index], name: sheetName }] })).toMatchObject({ ok: true, applied: true });
          });
        }
        if (change === 'another sheet in its place' || change === 'its sheet replaced') {
          const [sheetId] = handle.sheetInfo().sheetIds, [sheetName] = handle.sheetInfo().sheetNames;
          const apply = (step: XlsxEditStep) => act(async () => {
            expect(await api.applyEdits({ expectVersion: handle.version(), steps: [step] })).toMatchObject({ ok: true, applied: true });
          });
          await apply(change === 'its sheet replaced' ? { op: 'removeSheet', sheetId } : { op: 'renameSheet', sheetId, name: 'Archive' });
          await apply({ op: 'addSheet', name: sheetName, index: 0 });
          expect(handle.sheetInfo().sheetNames[0]).toBe(sheetName);
          const target = (a1: string) => ({ sheetId: handle.sheetInfo().sheetIds[0], range: { kind: 'a1' as const, a1 } });
          await apply({ op: 'setCellInputs', target: target('F10'), inputs: [['Title']] });
          await apply({ op: 'patchStyle', target: target('F10'), patch: change === 'its sheet replaced' ? { bold: true } : { italic: true } });
          await apply({ op: 'mergeCells', target: target('F10:G11') });
        }
        if (change === 'merged after the copy') await act(async () => {
          const target = { sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'F10:G11' } };
          expect(await api.applyEdits({ expectVersion: handle.version(), steps: [{ op: 'mergeCells', target }] }))
            .toMatchObject({ ok: true, applied: true });
        });
        await select('F20', 19);
        const depth = handle.historyState().undoDepth;
        const html = await (await clipboard.state.items[0].getType('text/html')).text();
        const shown = handle.sheetInfo().activeSheet;
        const pasting = change === 'no sheet list'
          ? spyOn(handle, 'sheetInfo').mockImplementation(() => { throw new Error('No sheet list'); }) : null;
        if (worker) pasteCells(fireEvent, grid, text, html);
        else fireEvent.keyDown(grid, { key: 'v', ctrlKey: true });
        await waitFor(() => expect(handle.cell(shown, 19, 5).input).toBe('Title'), MOUNTED);
        pasting?.mockRestore();
        expect(handle.mergedRanges(shown, 'F20')).toEqual(whole ? [{ start: { row: 19, col: 5 }, end: { row: 20, col: 6 } }] : []);
        expect(handle.selectionFormatting(shown, 'F20').bold).toBe(!asText);
        expect(handle.selectionFormatting(shown, 'F20').italic).toBe(false);
        expect(view.queryByTestId('xlsx-input-refusal')).toBeNull();
        if (change === 'filled neighbour') {
          expect(commits).toEqual(['19:5']);
          expect(handle.cell(shown, 20, 6).input).toBe('Keep');
        }
        expect(handle.historyState().undoDepth).toBe(depth + 1);
      } finally {
        view.unmount();
        clipboard.restore();
        capture.mockRestore();
        opening.mockRestore();
        open?.mockRestore();
      }
    }, 20_000);
  }

  it('worker pastes the copied text when a sheet is inserted in front during copy', async () => {
    const file = await hostProposalWorkbook();
    const session = await createTestWorkbookSession(file, undefined, { includeEditState: true });
    const open = spyOn(editableWorkbookSessionBackend, 'open').mockResolvedValue(session);
    const clipboard = gatedClipboard();
    const ready = readySignal<XlsxAsyncEditorApi>();
    const view = render(<XlsxWorkerEditor backend="peerless" file={file} defaultFonts={false} onReady={ready.onReady} />);
    try {
      const api = await ready.ready();
      const grid = view.getByTestId('xlsx-scroll');
      const read = session.call.cellInputs;
      let resume!: () => void;
      const pending = new Promise<void>((resolve) => { resume = resolve; });
      const copying = spyOn(session.call, 'cellInputs').mockImplementation(async (sheet, range, conventions) => {
        if (range === 'A1:A1') await pending;
        return read(sheet, range, conventions);
      });
      const list = session.call.sheets;
      const listing = spyOn(session.call, 'sheets').mockImplementationOnce(() => list())
        .mockImplementationOnce(async () => { await pending; return list(); });
      fireEvent.keyDown(grid, { key: 'c', ctrlKey: true });
      await waitFor(() => expect(copying).toHaveBeenCalledWith(0, 'A1:A1'), MOUNTED);
      expect(listing).toHaveBeenCalledTimes(2);
      copying.mockRestore();
      listing.mockRestore();
      await act(async () => {
        const added = await api.applyEdits({ expectVersion: await api.version(),
          steps: [{ op: 'addSheet', name: 'Front', index: 0 }] });
        if (!added.ok || !added.receipts[0].sheetId) throw new Error('Expected an inserted sheet');
        const target = { sheetId: added.receipts[0].sheetId, range: { kind: 'a1' as const, a1: 'A1' } };
        expect(await api.applyEdits({ expectVersion: added.version,
          steps: [{ op: 'setCellInputs', target, inputs: [['front']] }] })).toMatchObject({ ok: true, applied: true });
        resume();
      });
      clipboard.release();
      await waitFor(() => expect(clipboard.state.items).toHaveLength(1), MOUNTED);
      const text = await navigator.clipboard.readText();
      expect(text).toBe('front');
      const html = await (await clipboard.state.items[0].getType('text/html')).text();
      const name = view.getByTestId('xlsx-name-box');
      fireEvent.change(name, { target: { value: 'B5' } });
      fireEvent.keyDown(name, { key: 'Enter' });
      await waitFor(() => expect(session.selection?.activeCell).toMatchObject({ row: 4, col: 1 }), MOUNTED);
      pasteCells(fireEvent, grid, text, html);
      await waitFor(async () => {
        const pasted = await read(session.editState.activeSheet!, 'B5');
        expect(pasted.cells[0][0].input).toBe(text);
      }, MOUNTED);
    } finally {
      view.unmount();
      clipboard.restore();
      open.mockRestore();
    }
  }, 20_000);

  for (const step of [
    { op: 'addSheet', name: 'Front', index: 0 },
    { op: 'moveSheet', sheetId: 'sheet:0', index: 1 },
    { op: 'removeSheet', sheetId: 'sheet:0' },
    { op: 'renameSheet', sheetId: 'sheet:0', name: 'Renamed' },
  ] satisfies XlsxEditStep[]) {
    it(`in-thread paste takes formats only from the copied sheet after ${step.op}`, async () => {
      const source = openWorkbook(await hostProposalWorkbook());
      source.patchRangeStyle(0, 'B3', { bold: true });
      source.editCell(1, 2, 1, '100');
      source.patchRangeStyle(1, 'B3', { italic: true });
      const file = source.save();
      source.dispose();
      const clipboard = gatedClipboard();
      const capture = spyOn(CellClipboard.prototype, 'capture');
      const ready = readySignal<XlsxEditorApi>();
      const view = render(<XlsxEditor file={file} legacySyncApi experimentalWorkerOpen={false}
        defaultFonts={false} onReady={ready.onReady} />);
      try {
        const api = await ready.ready();
        const grid = view.getByTestId('xlsx-scroll');
        clipboard.release();
        await act(async () => { expect(api.selectCells(0, selectionAt({ row: 2, col: 1 }))).toBe(true); });
        fireEvent.keyDown(grid, { key: 'c', ctrlKey: true });
        await waitFor(() => expect(capture).toHaveBeenCalledTimes(1), MOUNTED);
        await act(async () => {
          expect(await api.applyEdits({ expectVersion: api.handle.version(), steps: [step] })).toMatchObject({ ok: true, applied: true });
        });
        const other = api.handle.sheetInfo().sheetNames.indexOf('Other');
        await act(async () => { expect(api.selectCells(other, selectionAt({ row: 4, col: 1 }))).toBe(true); });
        fireEvent.keyDown(grid, { key: 'v', ctrlKey: true });
        await waitFor(() => expect(api.handle.cell(other, 4, 1).input).toBe('100'), MOUNTED);
        expect(api.handle.selectionFormatting(other, 'B5').bold).toBe(step.op !== 'removeSheet');
        expect(api.handle.selectionFormatting(other, 'B5').italic).toBe(false);
      } finally {
        capture.mockRestore();
        clipboard.restore();
        view.unmount();
      }
    }, 20_000);
  }

  for (const worker of [false, true]) {
    const route = worker ? 'worker' : 'in-thread';
    for (const action of actions) {
      it(`${route} ${action} skips filtered rows`, () => exercise(worker, 'sheet', action), 20_000);
      it(`${route} ${action} includes a hand-hidden row without a filter`, () => exercise(worker, 'manual', action), 20_000);
      it(`${route} ${action} sends the original operations with an all-visible filter`, () => exercise(worker, 'visible', action), 20_000);
      it(`${route} ${action} keeps the original operations outside the filter body`, () => exercise(worker, 'outside', action), 20_000);
      it(`${route} ${action} skips rows hidden in a table beside a sheet filter`, () => exercise(worker, 'table', action), 20_000);
    }
    for (const action of ['Delete', 'Backspace'] as const) {
      it(`${route} gates only visible cells for ${action}`, () => exercise(worker, 'sheet', action, true), 20_000);
    }
    it(`${route} copy captures A2:C4 including hidden row 3`, () => exercise(worker, 'sheet', 'copy'), 20_000);
    it(`${route} cut captures and clears A2:C4 including hidden row 3`, () => exercise(worker, 'sheet', 'cut'), 20_000);
    it(`${route} cut gates all nine cells in A2:C4`, () => exercise(worker, 'sheet', 'cut', true), 20_000);
    it(`${route} copy and paste onto A2:C4 preserves every cell`, () => exercise(worker, 'sheet', 'copy and paste'), 20_000);
    it(`${route} pastes styles and merges in one undo`, () => exercise(worker, 'sheet', 'paste elsewhere', true), 20_000);
    it(`${route} falls back to inputs for a table copy`, () => exercise(worker, 'table', 'paste elsewhere', true), 20_000);
    it(`${route} pastes TODAY with a working conditional format clock`, () => exercise(worker, 'sheet', 'paste elsewhere', true, 'clock'), 20_000);
    it(`${route} pastes TODAY with the clock the host pinned`, () => exercise(worker, 'sheet', 'paste elsewhere', true, 'pinned clock'), 20_000);
    it(`${route} plain paste skips formatting and merges`, () => exercise(worker, 'sheet', 'paste elsewhere', true, 'plain'), 20_000);
    for (const change of ['text', 'format', 'plugin'] as const) {
      it(`${route} respects a ${change} change after copying`,
        () => exercise(worker, 'sheet', 'paste elsewhere', true, change), 20_000);
    }
    it(`${route} leaves the workbook untouched for a fully filtered selection`,
      () => exercise(worker, 'sheet', 'hidden only'), 20_000);
    it(`${route} ignores the previous sheet's hidden rows before the next paint`,
      () => exercise(worker, 'sheet', 'switch'), 20_000);
    it(`${route} preserves a row hidden by hand inside the filter body`, () => exercise(worker, 'hand inside', 'Delete'), 20_000);
    it(`${route} bold still formats the filtered row`, () => exercise(worker, 'sheet', 'bold'), 20_000);
    it(`${route} fill handle still writes the filtered row`, () => exercise(worker, 'sheet', 'fill'), 20_000);
  }
});
