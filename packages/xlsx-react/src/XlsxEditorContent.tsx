import { useInputConventions, writtenConventions, type FormatConventions } from './formatLocale';
import { columnLetter } from './columnLetter';
import { ConnectionEnded } from '@betteroffice/shared/ConnectionEnded';
import { applySharedState, isSharedStateRefusal } from '@betteroffice/shared/office-session/sharedState';
import { usePluginGestures } from '@betteroffice/shared/plugin-host/usePluginGestures';
import { commandReason } from './commands/evaluate';
import { isEngineTrap } from '@betteroffice/shared/office-session/trap';
import {
  anchorSelection, clearedCells, copiedRange, mergeAnchorCell, selectedBlock, selectionDataRequest, selectionHidden, selectionMerges,
  workbookSelectionMerges,
} from './selectionData';
import {
  marqueeBox,
  marqueeFills,
  MARQUEE_COLOR,
  MARQUEE_WIDTH,
  ACTIVE_CELL_WIDTH,
  SELECTION_FILL,
} from './selectionOutline';
import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import type { RefObject, SetStateAction } from 'react';
import {
  buildA11yGrid,
  cellAtPoint,
  cellRect,
  chartRegionAtPoint,
  extendTo,
  hyperlinkAtCell,
  initWasm,
  isPngExportAvailable,
  isProposalsAvailable,
  moveFocus,
  normalizeRange,
  openWorkbook,
  paintDisplayList,
  parseHyperlinkLocation,
  rangeRect,
  selectionAt,
  selectionKeyReducer,
  safeExternalHyperlink,
  toTsv,
} from '@betteroffice/xlsx';
import type {
  CalculationStatus,
  CellAddr,
  CellEdit,
  CellInputEdit,
  CellRange,
  CapturedFormat,
  ChartRegion,
  ChartResizeEdges,
  DisplayList,
  DrawCmd,
  Direction,
  EditResult,
  MergedRange,
  Proposal,
  SaveResult,
  Selection,
  SelectionData,
  SelectionLimits,
  SheetInfo,
  Viewport,
  WorkbookHandle,
  XlsxEditRefusal,
  XlsxEditRequest,
  XlsxEditResult,
  XlsxFindResult,
  XlsxValidationResult,
} from '@betteroffice/xlsx';
import type { AwarenessPeer, CollaborationReplica } from '@betteroffice/xlsx/collaboration';
import { XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from './sheetLimits';
import { followSheets, type SheetList } from './sheetList';
import {
  CellClipboard, clipboardMarker, copyRangeStep, holdsPicture, parseCellClipboardText, readCellClipboard,
  type CellCapture,
} from './clipboard';
import { localNowSerial } from '@betteroffice/xlsx/worker';
import { pastesWholeBlock, prepareRangePaste } from '../../../shared/office-session/xlsxClipboard';
import { chartResizeRect, chartResizeSpace, type ChartDragPreview, type SelectedChart } from './worker/chartResize';
import { ChartResizeHandles } from './worker/ChartResizeHandles';
import { useChartResizeGesture } from './worker/useChartResizeGesture';
import type { TranslationKey } from '@betteroffice/xlsx-i18n';
import { useTranslation } from './i18n';
import { useDefaultFonts } from './useDefaultFonts';
import { inThreadExportFaces, type InThreadFonts } from './useInThreadFonts';
import {
  createXlsxCommandController,
  XlsxCommandAdmissionError,
  XlsxHostRefusalError,
} from './commands/createXlsxCommandStore';
import { useXlsxCommand } from './commands/hooks';
import {
  createInputCoordinator,
  type InputCoordinatorHooks,
  type InputDraft,
} from './commands/inputCoordinator';
import { inPluginChrome, pluginEventStore } from './commands/pluginEvents';
import { engineStructuralRefusal, REFUSAL_CAUSE_KEYS } from './commands/refusalCause';
import type { XlsxCommandFailureCode } from './commands/types';
import { xlsxContextMenuSections, type XlsxContextFreezeTarget } from './contextMenu/menus';
import { useContextMenu } from '@betteroffice/shared/react-toolbar/ContextMenu';
import type { OverflowMenuEntry } from '@betteroffice/shared/react-toolbar/MenuList';
import { useCommandShortcuts, leavesEditor } from './commands/useCommandShortcuts';
import { useSaveRequest } from './commands/useSaveRequest';
import { useXlsxCommandBinding, type XlsxEditorBridge } from './commands/useXlsxCommands';
import { isSheetProtectedError } from './commands/workerInputErrors';
import { XlsxCommandContext } from './commands/XlsxCommandProvider';
import { EditorToolbar } from './components/EditorToolbar';
import { FillHandle, fillHandleAnchor } from './components/FillHandle';
import { EditorChromeContext } from './components/EditorToolbarContext';
import type { BorderStyle } from './components/Toolbar';
import { FormulaBarContext, type FormulaBarBinding } from './components/toolbar/FormulaBar';
import {
  toolbarRailStyle,
  toolbarSeparatorStyle,
  toolbarTheme,
} from '@betteroffice/shared/react-toolbar/theme';
import { ToolbarIcon } from './components/ui/ToolbarIcon';
import { ToolbarButtonBase } from './components/ui/ToolbarPrimitives';
import {
  expandRangeToMergedCells,
  PresenceStrip,
  RemoteSelections,
} from './presence/Presence';
import { ProposalsPanel } from './proposals/ProposalsPanel';
import {
  ReplaceDialog, type ReplaceDialogApi, type ReplaceDialogTarget, withSheetCatalog,
} from './components/ReplaceDialog';
import { cellInViewport, coversWholeTrack, deriveLimits, extendScrollExtent, positionAtPoint, scaledRect } from './viewer/sessionGeometry';
import { cellEditorColors } from './viewer/cellEditorColors';
import { paintedText, readsRightToLeft } from './viewer/cellReadingOrder';
import type {
  XlsxAdmission,
  XlsxPluginEditorAccess,
  XlsxPluginNavigator,
  XlsxRevealAlignment,
} from './plugins/createPluginClients';
import { PluginOverlays } from './plugins/PluginOverlays';
import { PluginRowGutter } from './plugins/PluginRowGutter';
import { ROW_GUTTER_WIDTH } from './plugins/rowDecorations';
import { frozenGridExtent, visibleGridRange } from './plugins/geometry';
import { PluginDock, useDockArea, type DockPlacement } from './plugins/PluginPanels';
import {
  cellEditable as cellEditableByPlugins, formatsGate, gateClear, GATE_CELL_LIMIT, gatePaste, gateWrites,
} from './plugins/editGate';
import type { XlsxPluginSelection } from './plugins/types';
import { useXlsxPluginHost } from './plugins/useXlsxPluginHost';

import { initialZoomScale } from './commands/evaluate';
import { WorkbookFailure } from './components/WorkbookFailure';
import { LoadingLayer } from './components/LoadingLayer';

import type { XlsxEditorApi, XlsxInThreadEditorProps, XlsxPointPosition } from './XlsxEditor.types';
import { XlsxSaveRefusedError } from './XlsxSaveRefusedError';
import { A11yGridTable } from './components/A11yGridCell';
import {
  COLUMN_HEADER_HEIGHT, SheetGrid, columnWidthFromPx, rowHeightFromPx,
} from './components/SheetGrid';
import type { SheetGridHeaderHandlers } from './components/SheetGrid';

/** The model's own extent, which a whole-track selection spans. */

function readOnlyRefusal(handle: WorkbookHandle): XlsxEditRefusal {
  return {
    ok: false,
    version: handle.version(),
    failure: { code: 'read-only', message: 'The editor is read-only' },
  };
}

/** the open in-cell editor: which cell it targets and its current draft text. */
interface EditState {
  row: number;
  col: number;
  value: string;
}

const COL_W = 96;
const ROW_H = 24;
const BRAND = '#217346';
const DEFAULT_XLSX_TOOLBAR_HEIGHT = 87;
const MAX_OVERLAY_MERGED_RANGES = 1024;
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const CHART_NUDGE_PX = 1;
const CHART_NUDGE_MULTIPLIER = 10;
const SHEET_MAX_ROW = 1_048_575;
const SHEET_MAX_COL = 16_383;
// how long a run of arrow presses may stay local before it lands as one edit.
const CHART_NUDGE_SETTLE_MS = 250;
const PAINT_SETTLE_MS = 1000;
const CHART_NUDGE_KEYS: Record<string, [number, number] | undefined> = {
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
};

// a placeholder grid frame so the shell paints something real when no file is
// open. real files render through the wasm display list instead.
function buildDemoDisplayList(width: number, height: number, cellText: string): DisplayList {
  const commands: DrawCmd[] = [
    { op: 'fillRect', x: 0, y: 0, w: width, h: height, color: '#ffffff' },
  ];
  const cols = Math.ceil(width / COL_W);
  const rows = Math.ceil(height / ROW_H);
  for (let c = 0; c <= cols; c++) {
    commands.push({
      op: 'line',
      x1: c * COL_W,
      y1: 0,
      x2: c * COL_W,
      y2: height,
      width: 1,
      color: '#e0e0e0',
    });
  }
  for (let r = 0; r <= rows; r++) {
    commands.push({
      op: 'line',
      x1: 0,
      y1: r * ROW_H,
      x2: width,
      y2: r * ROW_H,
      width: 1,
      color: '#e0e0e0',
    });
  }
  commands.push({ op: 'fillRect', x: 0, y: 0, w: width, h: ROW_H, color: '#f3f3f3' });
  commands.push({ op: 'fillRect', x: 0, y: 0, w: COL_W, h: height, color: '#f3f3f3' });
  commands.push({
    op: 'text',
    x: COL_W + 8,
    y: ROW_H + 18,
    text: cellText,
    fontSize: 14,
    color: '#202020',
    clip: { x: COL_W, y: ROW_H, w: COL_W * 3, h: ROW_H },
    align: 'left',
  });
  return { width, height, commands };
}

// trigger a browser download of a byte blob under the given name and mime type.
function downloadBytes(bytes: Uint8Array, name: string, mime: string): void {
  const blob = new Blob([new Uint8Array(bytes)], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
}

// the png download name derived from the workbook name: swap .xlsx for .png.
function pngName(fileName: string | undefined): string {
  return `${(fileName ?? 'workbook.xlsx').replace(/\.xlsx$/i, '')}.png`;
}

/** The workbook, sheet and range a clipboard command read when it was invoked. */
interface CellTarget {
  handle: WorkbookHandle;
  sheet: number;
  range: CellRange;
}

interface PaintMark {
  generation: number;
  mutation: number;
  /** Sheet and zoom. */
  view: string;
}

type PendingReady = { handle: WorkbookHandle; fire: () => void };

/** Fires the pending onReady once `handle` has painted. */
function releaseReady(pending: { current: PendingReady | null }, handle: WorkbookHandle): void {
  const ready = pending.current;
  if (ready?.handle !== handle) return;
  pending.current = null;
  ready.fire();
}

/** Whether a paint shows everything `wanted` asks for. */
function covers(painted: PaintMark, wanted: PaintMark): boolean {
  return (
    painted.generation === wanted.generation &&
    painted.view === wanted.view &&
    painted.mutation >= wanted.mutation
  );
}

/** Where one axis should scroll to reveal a track of `size` at `position`; null to stay. */
function revealAxis(
  position: number,
  size: number,
  frozen: boolean,
  scroll: number,
  body: number,
  align: XlsxRevealAlignment
): number | null {
  if (frozen) return null;
  if (align === 'start') return position;
  if (align === 'center') return Math.max(0, position - Math.max(0, body - size) / 2);
  if (position >= scroll && position + size <= scroll + body) return null;
  if (position < scroll || size >= body) return position;
  return Math.max(0, position + size - body);
}

/** The frozen panes' extent, read from a frame of the active sheet's top left corner. */
function frozenExtent(handle: WorkbookHandle, info: SheetInfo, viewport: Viewport) {
  const grid = handle.displayList({ ...viewport, x: 0, y: 0 }).grid;
  return frozenGridExtent(grid, info.frozenRows, info.frozenCols, viewport);
}

/** Scroll offsets, in unzoomed sheet pixels, that reveal a cell of the active sheet. */
function revealScroll(
  handle: WorkbookHandle,
  sheet: number,
  row: number,
  col: number,
  align: XlsxRevealAlignment,
  viewport: Viewport
): { x: number | null; y: number | null } {
  const info = handle.sheetInfo();
  const at = handle.cellPosition(sheet, row, col);
  const rect = handle.cellRect(sheet, row, col);
  const frozen =
    info.frozenRows > 0 || info.frozenCols > 0
      ? frozenExtent(handle, info, viewport)
      : { width: 0, height: 0 };
  return {
    x: revealAxis(
      at.x,
      rect.w,
      col < info.frozenCols,
      viewport.x,
      Math.max(0, viewport.width - frozen.width),
      align
    ),
    y: revealAxis(
      at.y,
      rect.h,
      row < info.frozenRows,
      viewport.y,
      Math.max(0, viewport.height - frozen.height),
      align
    ),
  };
}

/** Whether an event came from a plugin contribution, whose input never reaches the grid. */
function fromPlugin(event: React.SyntheticEvent): boolean {
  return pluginEventStore(event.nativeEvent) !== null || inPluginChrome(event.target);
}

/** A sheet of the open workbook by session id, or -1. */
function sheetIndexOf(handle: WorkbookHandle, sheetId: unknown): number {
  return typeof sheetId === 'string' ? handle.sheetInfo().sheetIds.indexOf(sheetId) : -1;
}

function isIndex(value: unknown): value is number {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0;
}

/** Whether `row`/`col` name a cell of `sheet`. */
function isCellOf(handle: WorkbookHandle, sheet: number, row: unknown, col: unknown): boolean {
  if (!isIndex(row) || !isIndex(col)) return false;
  try {
    handle.cellPosition(sheet, row, col);
    return true;
  } catch {
    return false;
  }
}

const visuallyHidden: React.CSSProperties = {
  position: 'absolute',
  width: 1,
  height: 1,
  margin: -1,
  padding: 0,
  border: 0,
  overflow: 'hidden',
  clip: 'rect(0 0 0 0)',
  whiteSpace: 'nowrap',
};

const workspaceStyles: Record<string, React.CSSProperties> = {
  workspace: { position: 'relative', display: 'flex', flex: 1, minWidth: 0, minHeight: 0 },
  center: {
    position: 'relative',
    display: 'flex',
    flexDirection: 'column',
    flex: 1,
    minWidth: 0,
    minHeight: 0,
  },
};

const xlsxToolbarStyles: Record<string, React.CSSProperties> = {
  shell: {
    flex: '0 0 auto',
    minHeight: DEFAULT_XLSX_TOOLBAR_HEIGHT,
    padding: '4px 0 5px',
    borderBottom: `1px solid ${toolbarTheme.line}`,
    background: '#ffffff',
    color: toolbarTheme.ink,
    boxSizing: 'border-box',
  },
  rail: {
    ...toolbarRailStyle,
    margin: '0 8px',
    overflowX: 'auto',
    overflowY: 'hidden',
  },
  host: {
    flex: '0 0 auto',
  },
  proposals: {
    marginLeft: 'auto',
    paddingLeft: 6,
    flex: '0 0 auto',
  },
  count: {
    display: 'inline-grid',
    placeItems: 'center',
    minWidth: 15,
    height: 15,
    marginLeft: -3,
    padding: '0 4px',
    borderRadius: 8,
    background: toolbarTheme.accent,
    color: toolbarTheme.accentInk,
    fontSize: 10,
    fontWeight: 700,
    lineHeight: 1,
    boxSizing: 'border-box',
  },
};

/**
 * React state whose latest value the command authority reads at once: the
 * setter updates the ref synchronously and schedules the render.
 */
function useSyncedState<T>(initial: T) {
  const [value, setValue] = useState(initial);
  const ref = useRef(value);
  const set = useCallback((next: SetStateAction<T>) => {
    ref.current = typeof next === 'function' ? (next as (previous: T) => T)(ref.current) : next;
    setValue(ref.current);
  }, []);
  return [value, set, ref] as const;
}

export interface XlsxInThreadHostFunctions {
  isOpen(): boolean;
  afterInput<T>(operation: () => T): Promise<T>;
  saveWithWarnings(): SaveResult;
  recalculate(): Promise<CalculationStatus>;
}

function editableCell(handle: WorkbookHandle, sheet: number, row: number, col: number, conventions?: FormatConventions) {
  return conventions ? handle.rangeCells(sheet, `${columnLetter(col)}${row + 1}`, conventions)[0][0] : handle.cell(sheet, row, col);
}

export function XlsxEditorContent({
  formatLocale,
  formulaLocale,
  file,
  fileName,
  onSave,
  downloadOnSave,
  onSaveRequest,
  onChange,
  onDocumentChange,
  initialZoom,
  loadingIndicator,
  style,
  onError,
  collaboration,
  onReady,
  asyncHostRef,
  openedFonts,
  className,
  readOnly = false,
  showSheetHeaders = false,
  fillHandle = false,
  allowHostProposals = false,
  defaultFonts,
  remoteFonts,
  loadFontFace,
  fontFamilies,
  toolbar,
  showToolbar = true,
  i18n,
  plugins,
  pluginGrants,
  onPluginError,
  shortcuts,
  onShortcutIssue,
}: Omit<XlsxInThreadEditorProps, 'file'> & {
  file?: Uint8Array;
  asyncHostRef?: RefObject<XlsxInThreadHostFunctions | undefined>;
  /** The fonts read from `fontSource`, `fontLoading` and `fonts`; they replace the deprecated font props. */
  openedFonts?: InThreadFonts;
}) {
  const { t, lang } = useTranslation();
  const conventions = useInputConventions(formatLocale, formulaLocale, file);
  const conventionsRef = useRef(conventions);
  conventionsRef.current = conventions;
  const collaborationEnabled = collaboration !== undefined;
  const collaborationClientId = collaboration?.clientId;
  const collaborationInitialUpdate = collaboration?.initialUpdate;
  const collaborationOnReplica = collaboration?.onReplica;
  const collaborationProvider = collaboration?.presence ?? collaboration?.provider;
  const [commandController] = useState(createXlsxCommandController);
  const scrollRef = useRef<HTMLDivElement>(null);
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const handleRef = useRef<WorkbookHandle | null>(null);
  const frameRef = useRef<DisplayList | null>(null);
  const hostPointRef = useRef<(x: number, y: number) => XlsxPointPosition | null>(() => null);
  // the exact frame on screen, stored with the zoom it was painted at. scroll
  // repaints are rAF-coalesced and a mutation republishes the frame, so hit
  // testing reads this snapshot rather than the live scroll offset or the
  // current model, either would answer for pixels that are not on screen.
  const paintedRef = useRef<{ frame: DisplayList; zoom: number; sheet: number;
    viewport: Viewport; version: string | null; handle: WorkbookHandle | null } | null>(null);
  const rafRef = useRef<number | null>(null);
  const [cellClipboard] = useState(() => new CellClipboard());
  const rootRef = useRef<HTMLDivElement>(null);
  usePluginGestures(rootRef);
  const editorInputRef = useRef<HTMLInputElement>(null);
  const formulaInputRef = useRef<HTMLInputElement>(null);
  const tabsRef = useRef<HTMLDivElement>(null);
  const draggingRef = useRef(false);
  const clickStartRef = useRef<CellAddr | null>(null);
  // an in-flight chart drag: which chart, and where the pointer went down.
  const chartDragRef = useRef<{ id: string; clientX: number; clientY: number } | null>(null);
  // an arrow-key burst not yet landed: the chart and the logical px accumulated.
  const nudgeRef = useRef<{ id: string; dx: number; dy: number } | null>(null);
  const nudgeTimerRef = useRef<number | null>(null);
  const suppressBlurRef = useRef(false);
  const pendingSheetViewRef = useRef(false);
  const flushNudgeRef = useRef<() => void>(() => {});
  const settlePendingEditsRef = useRef<() => boolean>(() => true);
  const hasRejectedRef = useRef<() => boolean>(() => false);
  // bumped when a workbook opens or closes; drafts and commands from an older
  // document never write into the next one.
  const generationRef = useRef(0);
  const mutationRef = useRef(0);
  const inputHooksRef = useRef<Omit<InputCoordinatorHooks, 'generation'> | null>(null);
  const [coordinator] = useState(() =>
    createInputCoordinator({
      generation: () => generationRef.current,
      seal: () => inputHooksRef.current?.seal() ?? {},
      sync: () => inputHooksRef.current?.sync(),
      write: (draft) => inputHooksRef.current?.write(draft) ?? false,
      close: (draft) => inputHooksRef.current?.close(draft),
      restore: (draft) => inputHooksRef.current?.restore(draft) ?? false,
    })
  );
  // an IME composition in the cell editor or formula bar, settled when it ends.
  const compositionRef = useRef<{
    source: InputDraft['source'];
    done: Promise<boolean>;
    settle: (ended: boolean) => void;
  } | null>(null);
  const suppressFormulaBlurRef = useRef(false);
  const paintMarkRef = useRef<PaintMark | null>(null);
  const paintWaitersRef = useRef<{ mark: PaintMark; resolve: (painted: boolean) => void }[]>([]);
  // latest onReady, read (not depended on) by the open effect so a changing
  // callback identity never reopens the workbook.
  const onReadyRef = useRef(onReady);
  onReadyRef.current = onReady;
  // the opened workbook's onReady, released by its first painted frame.
  const pendingReadyRef = useRef<PendingReady | null>(null);
  const onErrorRef = useRef(onError);
  onErrorRef.current = onError;
  const onChangeRef = useRef(onChange);
  onChangeRef.current = onChange;
  const onDocumentChangeRef = useRef(onDocumentChange);
  onDocumentChangeRef.current = onDocumentChange;
  const lastDocumentVersionRef = useRef<string | null>(null);
  const notifyDocumentChange = useCallback((opened: WorkbookHandle) => {
    const version = opened.version();
    if (version === lastDocumentVersionRef.current) return false;
    lastDocumentVersionRef.current = version;
    onDocumentChangeRef.current?.({ version });
    return true;
  }, []);
  const readOnlyRef = useRef(readOnly);
  readOnlyRef.current = readOnly;
  const allowHostProposalsRef = useRef(allowHostProposals);
  allowHostProposalsRef.current = allowHostProposals;

  const [sheetInfo, storeSheetInfo, sheetInfoRef] = useSyncedState<SheetInfo | null>(null);
  const sheetListRef = useRef<SheetList | null>(null);
  const sharedRef = useRef(collaborationEnabled);
  sharedRef.current = collaborationEnabled;
  const setSheetInfo = useCallback((next: SheetInfo | null) => {
    sheetListRef.current = next && followSheets(sheetListRef.current, next, sharedRef.current);
    storeSheetInfo(next);
  }, [storeSheetInfo]);
  const [renaming, setRenaming, renamingRef] = useSyncedState<number | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [joinRefused, setJoinRefused] = useState(false);
  const [refusal, setRefusal] = useState<{ code?: XlsxCommandFailureCode; message?: string } | null>(null);
  /** Shows a failed edit: a sheet protection refusal as a notice, anything else as a failure. */
  const reportEditFailure = useCallback((cause: unknown) => {
    if (isSheetProtectedError(cause)) setRefusal({ code: 'sheet-protected' });
    else setError(cause instanceof Error ? cause.message : String(cause));
  }, []);
  const [renderError, setRenderError] = useState<string | null>(null);
  const [frame, setFrame] = useState<DisplayList | null>(null);
  const [selection, setRawSelection, selectionRef] = useSyncedState<Selection | null>(null);
  const [editing, setEditing] = useState<EditState | null>(null);
  const [focusedCell, setFocusedCell] = useState<CellEdit | null>(null);
  const [formulaDraft, setFormulaDraft] = useState<string | null>(null);
  const [zoom, setZoom, zoomRef] = useSyncedState(initialZoomScale(initialZoom));
  const [revision, setRevision] = useState(0);
  const [dragging, setDragging] = useState(false);
  // the selected chart, and the live pointer offset while it is dragged.
  // `movable` rides along so the arrow keys never depend on a frame lookup.
  const [selectedChart, setSelectedChart, selectedChartRef] = useSyncedState<SelectedChart | null>(null);
  const [chartPreview, setChartPreview] = useState<ChartDragPreview | null>(null);
  // the resize commit lives behind a ref so the gesture hook can be installed
  // before the read-only cleanup effect that cancels it.
  const resizeChartRef = useRef<(edges: ChartResizeEdges) => void>(() => {});
  const { start: startChartResize, cancel: cancelChartResize, nudge: nudgeChartResize,
    active: chartResizeActive } = useChartResizeGesture({
    zoom: () => zoomRef.current,
    preview: setChartPreview,
    commit: (_handle, edges) => resizeChartRef.current(edges),
  });
  // logical-px preview of an arrow burst that has not landed yet.
  const [nudgeOffset, setNudgeOffset] = useState<{ x: number; y: number } | null>(null);
  const [visibleMergedRanges, setVisibleMergedRanges] = useState<readonly MergedRange[]>([]);
  const mergedRangesRef = useRef<{ sheet: number; ranges: readonly MergedRange[] } | null>(null);
  const merges = () => workbookSelectionMerges(handleRef.current, activeSheetRef.current,
    selectionMerges(mergedRangesRef.current?.sheet === activeSheetRef.current ? mergedRangesRef.current.ranges : undefined));
  const setSelection = useCallback((next: SetStateAction<Selection | null>) => {
    const selected = typeof next === 'function' ? next(selectionRef.current) : next;
    setRawSelection(selected ? anchorSelection(selected, workbookSelectionMerges(handleRef.current, activeSheetRef.current)) : null);
  }, []);
  const borderStyleChoiceRef = useRef<BorderStyle | undefined>(undefined);
  const borderColorChoiceRef = useRef<string | undefined>(undefined);
  const [capturedFormat, setCapturedFormat, capturedFormatRef] =
    useSyncedState<CapturedFormat | null>(null);
  const paintSourceRef = useRef<string | null>(null);
  const [proposals, setProposals, proposalsRef] = useSyncedState<Proposal[]>([]);
  const [proposalsPanelOpen, setProposalsPanelOpen, proposalsPanelOpenRef] =
    useSyncedState(false);
  const [replaceOpen, setReplaceOpen] = useState(false);
  const [replaceTarget, setReplaceTarget] = useState<ReplaceDialogTarget | null>(null);
  const [collaborationReplica, setCollaborationReplica] =
    useState<CollaborationReplica | null>(null);
  const [awarenessPeers, setAwarenessPeers] = useState<readonly AwarenessPeer[]>([]);
  // a1 lists keyed by proposal id: cells that drifted since a proposal was
  // staged, surfaced when accepting it throws a StaleProposalError.
  const [staleFor, setStaleFor] = useState<Record<string, string[]>>({});

  const activeSheet = sheetInfo?.activeSheet ?? 0;
  const activeSheetRef = useMemo(
    () => ({
      get current() {
        return sheetInfoRef.current?.activeSheet ?? 0;
      },
    }),
    [sheetInfoRef]
  );

  const draftFor = useCallback(
    (source: InputDraft['source'], row: number, col: number, value: string): InputDraft => ({
      generation: generationRef.current,
      sheet: activeSheetRef.current,
      row,
      col,
      value,
      source,
      formatConventions: coordinator.draft ? coordinator.draft.formatConventions : conventions,
    }),
    [coordinator, conventions]
  );

  const showDraft = useCallback((draft: InputDraft) => {
    setSelection(selectionAt({ row: draft.row, col: draft.col }));
    if (draft.source === 'cell') setEditing({ row: draft.row, col: draft.col, value: draft.value });
    else setFormulaDraft(draft.value);
  }, []);

  const showRejected = useCallback(
    (sheet: number) => {
      if (coordinator.draft) return;
      const entry = coordinator.rejected.find(
        (candidate) => candidate.sheet === sheet && candidate.generation === generationRef.current
      );
      if (!entry) return;
      coordinator.setDraft(entry);
      showDraft(entry);
    },
    [coordinator, showDraft]
  );

  const dropDrafts = useCallback(() => {
    coordinator.setDraft(null);
    setEditing(null);
    setFormulaDraft(null);
  }, [coordinator]);

  const clearSelection = useCallback(() => {
    if (!settlePendingEditsRef.current()) return;
    setSelection(null);
    setSelectedChart(null);
    setChartPreview(null);
    dropDrafts();
    setCapturedFormat(null);
    paintSourceRef.current = null;
    showRejected(activeSheetRef.current);
    commandController.refresh();
  }, [
    dropDrafts,
    showRejected,
    activeSheetRef,
    commandController,
    setSelection,
    setSelectedChart,
    setCapturedFormat,
  ]);

  /** Makes `sheet` active with `next` selected; pending input is already settled. */
  const showSheet = useCallback(
    (handle: WorkbookHandle, sheet: number, next: Selection | null) => {
      handle.setActiveSheet(sheet);
      setRenaming(null);
      setSheetInfo(handle.sheetInfo());
      setSelection(next ? structuredClone(next) : null);
      setSelectedChart(null);
      setChartPreview(null);
      dropDrafts();
      setCapturedFormat(null);
      paintSourceRef.current = null;
      showRejected(sheet);
      setError(null);
      setRefusal(null);
      commandController.refresh();
    },
    [dropDrafts, showRejected, commandController, setRenaming]
  );

  const selectCells = useCallback(
    (sheet: number, nextSelection: Selection): boolean => {
      const handle = handleRef.current;
      if (!handle || !Number.isInteger(sheet)) return false;
      try {
        const info = handle.sheetInfo();
        if (sheet < 0 || sheet >= info.sheetNames.length) return false;
        handle.cellPosition(sheet, nextSelection.anchor.row, nextSelection.anchor.col);
        const position = handle.cellPosition(
          sheet,
          nextSelection.focus.row,
          nextSelection.focus.col
        );
        if (!settlePendingEditsRef.current()) return false;
        showSheet(handle, sheet, nextSelection);
        requestAnimationFrame(() => {
          const scroll = scrollRef.current;
          if (!scroll) return;
          scroll.scrollLeft = position.x * zoomRef.current;
          scroll.scrollTop = position.y * zoomRef.current;
        });
        return true;
      } catch {
        return false;
      }
    },
    [showSheet]
  );

  /**
   * Scrolls `row`/`col` of the active `sheet` into view on the next frame, once the sheet's
   * extent is laid out, and only while that workbook, sheet and `live` still hold.
   */
  const revealCell = useCallback(
    (sheet: number, row: number, col: number, align: XlsxRevealAlignment, live: () => boolean) => {
      const handle = handleRef.current;
      const generation = generationRef.current;
      requestAnimationFrame(() => {
        const scroll = scrollRef.current;
        if (
          !scroll ||
          !handle ||
          !live() ||
          handleRef.current !== handle ||
          generationRef.current !== generation ||
          activeSheetRef.current !== sheet
        ) {
          return;
        }
        try {
          const zoom = zoomRef.current;
          const info = sheetInfoRef.current;
          if (info) setSheetInfo(extendScrollExtent(scroll, info, handle.cellRect(sheet, row, col), zoom));
          const target = revealScroll(handle, sheet, row, col, align, {
            x: scroll.scrollLeft / zoom,
            y: scroll.scrollTop / zoom,
            width: scroll.clientWidth / zoom,
            height: scroll.clientHeight / zoom,
          });
          if (target.x !== null) scroll.scrollLeft = target.x * zoom;
          if (target.y !== null) scroll.scrollTop = target.y * zoom;
        } catch {}
      });
    },
    [activeSheetRef]
  );

  const revealedZoom = useRef(zoom);
  useEffect(() => {
    if (revealedZoom.current === zoom) return;
    const previousZoom = revealedZoom.current;
    revealedZoom.current = zoom;
    const selected = selectionRef.current;
    const scroll = scrollRef.current;
    const handle = handleRef.current;
    if (!selected || !scroll || !handle) return;
    const { row, col } = selected.focus;
    if (cellInViewport(scroll, handle.cellRect(activeSheetRef.current, row, col), previousZoom)) {
      revealCell(activeSheetRef.current, row, col, 'nearest', () => selectionRef.current === selected);
    }
  }, [zoom, revealCell]);

  useEffect(() => {
    if (!readOnly) return;
    setRenaming(null);
    dropDrafts();
    setCapturedFormat(null);
    paintSourceRef.current = null;
    chartDragRef.current = null;
    cancelChartResize();
    setChartPreview(null);
    nudgeRef.current = null;
    setNudgeOffset(null);
    if (nudgeTimerRef.current != null) clearTimeout(nudgeTimerRef.current);
    nudgeTimerRef.current = null;
  }, [readOnly, cancelChartResize, setRenaming]);

  // whether the embedded core was built with png export (raster cargo feature).
  // stable for the module's lifetime, so the export control can pre-disable.
  const pngExportAvailable = useMemo(() => isPngExportAvailable(), []);

  // whether the embedded core exposes the proposals api; gates all proposal
  // chrome so the editor degrades cleanly against an older module.
  const proposalsAvailable = useMemo(() => isProposalsAvailable(), []);

  // runs a host read or batch in the input queue, after the input accepted before it.
  const afterInput = useCallback(
    <T,>(opened: WorkbookHandle, operation: () => T): Promise<T> => {
      if (handleRef.current !== opened) {
        return Promise.reject(new XlsxCommandAdmissionError('document-replaced'));
      }
      return coordinator.runAfterPendingInput(() => {
        if (handleRef.current !== opened) throw new XlsxCommandAdmissionError('document-replaced');
        return operation();
      });
    },
    [coordinator]
  );

  /** `afterInput`, reporting why admitted work could not run instead of throwing. */
  const admit = useCallback(
    async <T,>(opened: WorkbookHandle, operation: () => T): Promise<XlsxAdmission<T>> => {
      try {
        return { ok: true, value: await afterInput(opened, operation) };
      } catch (error) {
        if (!(error instanceof XlsxCommandAdmissionError)) throw error;
        const replaced = error.code === 'document-replaced' || error.code === 'editor-unavailable';
        return { ok: false, code: replaced ? 'document-replaced' : 'input-failed', error };
      }
    },
    [afterInput]
  );

  /**
   * The editor's batch path after pending input: `authorize`, read-only, apply inside
   * `commit`, `onChange`.
   */
  const applyBatch = useCallback(
    <Refusal,>(
      opened: WorkbookHandle,
      request: XlsxEditRequest,
      authorize?: () => Refusal | null,
      commit: <T>(write: () => T) => T = (write) => write()
    ): XlsxEditResult | Refusal => {
      const denied = authorize?.() ?? null;
      if (denied) return denied;
      if (readOnlyRef.current) return readOnlyRefusal(opened);
      const result = commit(() => opened.applyEdits(request));
      if (result.ok && result.applied) {
        notifyDocumentChange(opened);
        onChangeRef.current?.();
        commandController.refresh();
      }
      return result;
    },
    [commandController, notifyDocumentChange]
  );

  // re-read the pending proposal list and queue a repaint, ghosts paint into
  // the engine frame, so every lifecycle change (propose/accept/reject) must
  // republish it. safe to call against an old core (the loader returns an
  // empty list).
  const refreshProposals = useCallback(() => {
    const handle = handleRef.current;
    if (!handle) {
      setProposals([]);
      return;
    }
    try {
      setProposals(handle.listProposals());
    } catch {
      setProposals([]);
    }
    setRevision((r) => r + 1);
  }, []);

  const pluginEditorRef = useRef<{
    admit: typeof admit;
    applyBatch: typeof applyBatch;
    navigator: XlsxPluginNavigator | null;
  }>({ admit, applyBatch, navigator: null });
  pluginEditorRef.current.admit = admit;
  pluginEditorRef.current.applyBatch = applyBatch;
  const [pluginAccess] = useState<XlsxPluginEditorAccess>(() => {
    const navigator = () => {
      const current = pluginEditorRef.current.navigator;
      if (!current) throw new Error('The editor is not ready');
      return current;
    };
    return {
      handle: () => handleRef.current,
      admit: (handle, operation) => pluginEditorRef.current.admit(handle, operation),
      readOnlyRefusal: (handle) => (readOnlyRef.current ? readOnlyRefusal(handle) : null),
      applyEdits: (handle, request, authorize, commit) =>
        pluginEditorRef.current.applyBatch(handle, request, authorize, commit),
      commands: () => commandController,
      navigator: {
        selectCells: (...args) => navigator().selectCells(...args),
        scrollToCell: (...args) => navigator().scrollToCell(...args),
      },
    };
  });
  const [openedHandle, setOpenedHandle] = useState<WorkbookHandle | null>(null);
  const workbookFonts = openedFonts?.current;
  const fontsPending = openedFonts?.pending === true;
  const paintWithDefaultFonts = useDefaultFonts(openedHandle, null, openedFonts ? false : defaultFonts,
    () => setRevision((revision) => revision + 1),
    () => { if (canvasRef.current) canvasRef.current.dataset.defaultFonts = 'settled'; }, remoteFonts, loadFontFace, workbookFonts);
  useEffect(() => { if (workbookFonts) setRevision((revision) => revision + 1); }, [workbookFonts]);
  const pluginSelection = useMemo<XlsxPluginSelection>(() => {
    const sheetId = sheetInfo?.sheetIds[activeSheet];
    if (sheetId === undefined) return null;
    return {
      sheetId,
      sheetIndex: activeSheet,
      cells: selection ? structuredClone(selection) : null,
      chartId: selectedChart?.id ?? null,
    };
  }, [sheetInfo, activeSheet, selection, selectedChart]);
  const pluginHost = useXlsxPluginHost({ locale: lang, focusRoot: scrollRef,
    plugins,
    pluginGrants,
    onPluginError,
    access: pluginAccess,
    commands: commandController,
    readOnly,
    handle: openedHandle,
    selection: pluginSelection,
    selectionPaintReady: (sheet) => {
      const mark = { generation: generationRef.current, mutation: mutationRef.current,
        view: `${sheet}:${zoomRef.current}` };
      const previous = paintMarkRef.current;
      const pending = sheet === activeSheetRef.current &&
        (rafRef.current !== null || !previous || !covers(previous, mark));
      return () => !pending || (paintMarkRef.current !== previous &&
        paintMarkRef.current !== null && covers(paintMarkRef.current, mark));
    },
    proposals,
    staleFor,
    proposalsPending: () => coordinator.pending,
    canvasRef,
    positionAtPoint: (clientX, clientY) => hostPointRef.current(clientX, clientY),
    t,
  });
  const beginPluginLoad = pluginHost.beginLoad;
  const editGate = pluginHost.host;

  /** Whether plugins let the user type into a cell of the active sheet. */
  const cellEditable = useCallback(
    (row: number, col: number): boolean => {
      const handle = handleRef.current;
      return !handle || cellEditableByPlugins(editGate, handle, activeSheetRef.current, { row, col });
    },
    [editGate, activeSheetRef]
  );

  /** Shows a plugin refusal, or passes the inputs a gate let through. */
  const gateOutcome = useCallback((gated: CellInputEdit[] | XlsxHostRefusalError) => {
    if (!Array.isArray(gated)) setRefusal({ message: gated.message });
    return gated;
  }, []);
  const presentGrid = pluginHost.presentGrid;
  const [dockAreaRef, dockArea] = useDockArea(pluginHost.managed);

  // open the workbook when the file changes; dispose it on change/unmount and
  // reset all editing state so a dropped file starts clean.
  useEffect(() => {
    generationRef.current += 1;
    beginPluginLoad();
    setOpenedHandle(null);
    setRenaming(null);
    dropDrafts();
    setSelectedChart(null);
    cancelChartResize();
    setChartPreview(null);
    // a burst belongs to the document it was typed on: its timer would fire
    // against whatever workbook `handleRef` holds by then.
    nudgeRef.current = null;
    setNudgeOffset(null);
    if (nudgeTimerRef.current != null) {
      clearTimeout(nudgeTimerRef.current);
      nudgeTimerRef.current = null;
    }
    setProposals([]);
    setStaleFor({});
    setProposalsPanelOpen(false);
    setCollaborationReplica(null);
    setVisibleMergedRanges([]);
    mergedRangesRef.current = null;
    borderStyleChoiceRef.current = undefined;
    borderColorChoiceRef.current = undefined;
    setCapturedFormat(null);
    setRenderError(null);
    setRefusal(null);
    paintSourceRef.current = null;
    pendingSheetViewRef.current = false;
    paintedRef.current = null;
    if (!file) {
      handleRef.current = null;
      setSheetInfo(null);
      setSelection(null);
      setError(null);
      return;
    }
    handleRef.current = null;
    setSheetInfo(null);
    setSelection(null);
    let handle: WorkbookHandle | null = null;
    let unsubscribeUpdates = () => {};
    let cleanupReady = () => {};
    let disposed = false;
    const runReadyCleanup = () => {
      const cleanup = cleanupReady;
      cleanupReady = () => {};
      try {
        cleanup();
      } catch {}
    };
    setJoinRefused(false);
    const failOpen = (e: unknown) => {
      if (pendingReadyRef.current?.handle === handle) pendingReadyRef.current = null;
      runReadyCleanup();
      unsubscribeUpdates();
      unsubscribeUpdates = () => {};
      handle?.dispose();
      handle = null;
      handleRef.current = null;
      setSheetInfo(null);
      setSelection(null);
      setJoinRefused(isSharedStateRefusal(e));
      setError(e instanceof Error ? e.message : String(e));
      try { onErrorRef.current?.(e instanceof Error ? e : new Error(String(e))); } catch {}
    };
    void initWasm().then(
      () => {
        if (disposed) return;
        try {
          handle = openWorkbook(file, {
            collaborative: collaborationEnabled,
            clientId: collaborationClientId,
            ...conventionsRef.current?.formulaLocale && { formulaLocale: conventionsRef.current.formulaLocale },
          });
          if (collaborationInitialUpdate) {
            const opened = handle;
            applySharedState(() => opened.applyUpdate(collaborationInitialUpdate.slice()));
          }
          handleRef.current = handle;
          lastDocumentVersionRef.current = handle.version();
          const opened = handle;
          const refreshAfterMutation = () => {
            cellClipboard.changed();
            mutationRef.current += 1;
            setSheetInfo(opened.sheetInfo());
            setRevision((current) => current + 1);
            setStaleFor({});
            refreshProposals();
            setError(null);
          };
          const offUpdates = handle.onUpdate((_update, _origin, { fromPeer }) => {
            if (disposed || !handle) return;
            try {
              refreshAfterMutation();
              if (notifyDocumentChange(handle) && fromPeer) onChangeRef.current?.();
            } catch (e) {
              setError(e instanceof Error ? e.message : String(e));
            }
          });
          unsubscribeUpdates = offUpdates;
          let offProposals: (() => void) | undefined;
          try {
            if (typeof handle.onProposalChange === 'function') {
              const unsubscribe = handle.onProposalChange(() => {
                if (!disposed && handle && handleRef.current === handle) refreshProposals();
              });
              if (typeof unsubscribe === 'function') offProposals = unsubscribe;
            }
          } catch {}
          unsubscribeUpdates = () => {
            try { offUpdates(); }
            finally {
              try { offProposals?.(); } catch {}
            }
          };
          pendingSheetViewRef.current = true;
          setSheetInfo(handle.sheetInfo());
          setSelection(selectionAt({ row: 0, col: 0 }));
          setCollaborationReplica(handle);
          setError(null);
          refreshProposals();
          const save = <T,>(serialize: () => T): T => {
            if (handleRef.current !== opened) throw new XlsxCommandAdmissionError('document-replaced');
            if (hasRejectedRef.current()) throw new XlsxSaveRefusedError('input-failed');
            if (coordinator.pending || compositionRef.current || chartDragRef.current || draggingRef.current) {
              throw new XlsxSaveRefusedError('input-pending');
            }
            if (!settlePendingEditsRef.current()) throw new XlsxSaveRefusedError('input-failed');
            return serialize();
          };
          const api: XlsxEditorApi = {
            clearSelection,
            commands: commandController.store,
            handle,
            refreshProposals,
            proposeChanges: async (request) => {
              try {
                const captured = structuredClone(request);
                return await afterInput(opened, () => {
                  if (readOnlyRef.current && !allowHostProposalsRef.current) {
                    return { ok: false as const, failure: commandReason('read-only', null) };
                  }
                  const proposal = opened.propose(captured.agentId, captured.note ?? null, captured.edits);
                  refreshProposals();
                  return { ok: true as const, proposal };
                });
              } catch (error) {
                const code = error instanceof XlsxCommandAdmissionError ? error.code : 'command-failed';
                return { ok: false as const, failure: commandReason(code, null) };
              }
            },
            focus: () => scrollRef.current?.focus(),
            flushPendingInput: async () => {
              if (handleRef.current !== opened) throw new XlsxCommandAdmissionError('document-replaced');
              if (draggingRef.current) throw new XlsxCommandAdmissionError('gesture-active');
              await afterInput(opened, () => {});
              if (handleRef.current !== opened) throw new XlsxCommandAdmissionError('document-replaced');
            },
            getPositionAtPoint: (x, y) => handleRef.current === opened ? hostPointRef.current(x, y) : null,
            save: () => save(() => opened.save()),
            selectCells,
            version: () => afterInput(opened, () => opened.version()),
            readCells: (request) => afterInput(opened, () => opened.readCells(request)),
            findText: (request) => afterInput(opened, () => opened.findText(request)),
            validateEdits: async (request) => {
              if (readOnlyRef.current && handleRef.current === opened) {
                return readOnlyRefusal(opened);
              }
              return afterInput(opened, () =>
                readOnlyRef.current ? readOnlyRefusal(opened) : opened.validateEdits(request)
              );
            },
            applyEdits: async (request) => {
              if (readOnlyRef.current && handleRef.current === opened) {
                return readOnlyRefusal(opened);
              }
              return afterInput(opened, () => applyBatch(opened, request));
            },
          };
          pendingReadyRef.current = {
            handle: opened,
            fire: () => {
              if (disposed || handleRef.current !== opened) return;
              try {
                if (asyncHostRef) asyncHostRef.current = {
                  isOpen: () => !disposed,
                  afterInput: (operation) => afterInput(opened, operation),
                  saveWithWarnings: () => save(() => opened.saveWithWarnings()),
                  recalculate: async () => {
                    const assertWritable = () => {
                      if (readOnlyRef.current) {
                        const refusal = readOnlyRefusal(opened);
                        throw Object.assign(new Error(refusal.failure.message), refusal, { code: refusal.failure.code });
                      }
                    };
                    if (handleRef.current === opened) assertWritable();
                    return afterInput(opened, () => {
                      assertWritable();
                      const before = opened.version();
                      const result = opened.recalculate();
                      if (opened.version() !== before) {
                        refreshAfterMutation();
                        notifyDocumentChange(opened);
                        onChangeRef.current?.();
                        commandController.refresh();
                      }
                      return result;
                    });
                  },
                };
                const cleanup = onReadyRef.current?.(api);
                if (typeof cleanup === 'function') {
                  if (disposed) cleanup();
                  else cleanupReady = cleanup;
                }
              } catch (e) {
                failOpen(e);
                return;
              }
              if (!disposed) setOpenedHandle(opened);
            },
          };
        } catch (e) {
          failOpen(e);
        }
      },
      (e: unknown) => {
        if (disposed) return;
        handleRef.current = null;
        setSheetInfo(null);
        setSelection(null);
        setError(e instanceof Error ? e.message : String(e));
        try { onErrorRef.current?.(e instanceof Error ? e : new Error(String(e))); } catch {}
      }
    );
    return () => {
      disposed = true;
      compositionRef.current?.settle(false);
      compositionRef.current = null;
      if (pendingReadyRef.current?.handle === handle) pendingReadyRef.current = null;
      runReadyCleanup();
      unsubscribeUpdates();
      handle?.dispose();
      handleRef.current = null;
      coordinator.reset();
    };
  }, [
    file,
    collaborationEnabled,
    collaborationClientId,
    collaborationInitialUpdate,
    clearSelection,
    afterInput,
    applyBatch,
    beginPluginLoad,
    commandController,
    coordinator,
    notifyDocumentChange,
    refreshProposals,
    selectCells,
    setRenaming,
  ]);

  useEffect(() => {
    if (!sheetInfo || !pendingSheetViewRef.current) return;
    const scroll = scrollRef.current;
    if (!scroll) return;
    pendingSheetViewRef.current = false;
    scroll.scrollLeft = sheetInfo.initialScrollX * zoom;
    scroll.scrollTop = sheetInfo.initialScrollY * zoom;
  }, [sheetInfo, zoom]);

  useEffect(() => {
    if (!collaborationOnReplica || !collaborationReplica) return;
    collaborationOnReplica(collaborationReplica);
    return () => collaborationOnReplica(null);
  }, [collaborationOnReplica, collaborationReplica]);

  useEffect(() => {
    setAwarenessPeers([]);
    if (!collaborationProvider) return;
    return collaborationProvider.onAwareness((peers) => setAwarenessPeers([...peers]));
  }, [collaborationProvider]);

  useEffect(() => {
    return () => collaborationProvider?.setCursor(null);
  }, [collaborationProvider]);

  useEffect(() => {
    if (!collaborationProvider) return;
    const sheet = sheetInfo?.sheetIds[activeSheet];
    if (!selection || !sheet) {
      collaborationProvider.setCursor(null);
      return;
    }
    const range = normalizeRange(selection);
    collaborationProvider.setCursor({
      sheet,
      anchor: selection.range ? { row: range.top, col: range.left } : { ...selection.anchor },
      head: selection.range ? { row: range.bottom, col: range.right } : { ...selection.focus },
    });
  }, [collaborationProvider, selection, sheetInfo, activeSheet, revision]);

  // paint the current scroll window into the canvas and publish the frame for
  // overlays + a11y. reads refs so it stays identity-stable across renders.
  const doPaint = useCallback(() => {
    const scroll = scrollRef.current;
    const canvas = canvasRef.current;
    if (!scroll || !canvas) return;
    const ctx = canvas.getContext('2d');
    if (!ctx) {
      if (handleRef.current) releaseReady(pendingReadyRef, handleRef.current);
      return;
    }
    const dpr = window.devicePixelRatio || 1;
    const w = scroll.clientWidth;
    const h = scroll.clientHeight;
    if (w === 0 || h === 0) return;
    canvas.width = Math.round(w * dpr);
    canvas.height = Math.round(h * dpr);
    canvas.style.width = `${w}px`;
    canvas.style.height = `${h}px`;
    const logicalWidth = w / zoom;
    const logicalHeight = h / zoom;
    const viewport = {
      x: scroll.scrollLeft / zoom,
      y: scroll.scrollTop / zoom,
      width: logicalWidth,
      height: logicalHeight,
    };
    const handle = handleRef.current;
    const failPaint = (paintError: unknown) => {
      frameRef.current = null;
      paintedRef.current = null;
      presentGrid(null);
      setFrame(null);
      setRenderError(paintError instanceof Error ? paintError.message : String(paintError));
      if (handle) releaseReady(pendingReadyRef, handle);
    };
    let dl: DisplayList;
    if (handle) {
      try {
        dl = handle.displayList(conventions ? { ...viewport, formatConventions: conventions } : viewport);
      } catch (paintError) {
        failPaint(paintError);
        return;
      }
    } else {
      dl = buildDemoDisplayList(logicalWidth, logicalHeight, t('editor.demoCellText'));
    }
    let nextMergedRanges: readonly MergedRange[] = [];
    const grid = dl.grid;
    const visibleRange = grid ? visibleGridRange(grid) : null;
    if (handle && visibleRange) {
      try {
        const from = handle.cell(activeSheet, visibleRange.top, visibleRange.left).a1;
        const to = handle.cell(activeSheet, visibleRange.bottom, visibleRange.right).a1;
        nextMergedRanges = handle
          .mergedRanges(activeSheet, `${from}:${to}`)
          .slice(0, MAX_OVERLAY_MERGED_RANGES);
      } catch {}
    }
    try {
      canvas.dataset.defaultFonts = paintWithDefaultFonts(dl, (list) => paintDisplayList(ctx, list, dpr * zoom)) && !fontsPending
        ? 'settled' : 'pending';
    } catch (paintError) {
      failPaint(paintError);
      return;
    }
    frameRef.current = dl;
    let version: string | null = null;
    try {
      version = handle ? handle.version() : null;
    } catch {}
    paintedRef.current = { frame: dl, zoom, sheet: activeSheet, viewport, handle, version };
    const painted: PaintMark = {
      generation: generationRef.current,
      mutation: mutationRef.current,
      view: `${activeSheet}:${zoom}`,
    };
    paintMarkRef.current = painted;
    const sheetId = sheetInfoRef.current?.sheetIds[activeSheet];
    presentGrid(
      version !== null && sheetId !== undefined
        ? { frame: dl, zoom, version, sheetId, sheet: activeSheet, viewport }
        : null
    );
    setRenderError(null);
    setVisibleMergedRanges(nextMergedRanges);
    mergedRangesRef.current = { sheet: activeSheet, ranges: nextMergedRanges };
    setFrame(dl);
    if (!handle) return;
    const waiters = paintWaitersRef.current;
    paintWaitersRef.current = waiters.filter((waiter) => !covers(painted, waiter.mark));
    for (const waiter of waiters) if (covers(painted, waiter.mark)) waiter.resolve(true);
    releaseReady(pendingReadyRef, handle);
    return dl;
  }, [activeSheet, paintWithDefaultFonts, fontsPending, presentGrid, t, zoom, conventions]);

  // paint loop: repaint on scroll/resize (rAF-coalesced) and whenever the open
  // workbook, active sheet, or a mutation (revision) changes the pixels.
  useEffect(() => {
    const scroll = scrollRef.current;
    if (!scroll) return;
    const paint = () => {
      if (doPaint()?.conditionalPending) schedulePaint();
    };
    const schedulePaint = () => {
      if (rafRef.current != null) return;
      rafRef.current = requestAnimationFrame(() => {
        rafRef.current = null;
        paint();
      });
    };
    paint();
    scroll.addEventListener('scroll', schedulePaint, { passive: true });
    const observer = new ResizeObserver(schedulePaint);
    observer.observe(scroll);
    return () => {
      scroll.removeEventListener('scroll', schedulePaint);
      observer.disconnect();
      if (rafRef.current != null) {
        cancelAnimationFrame(rafRef.current);
        rafRef.current = null;
      }
    };
  }, [doPaint, sheetInfo, error, revision]);

  // true once the canvas paints every committed change; false if none does in time.
  const afterPaint = useCallback((): Promise<boolean> => {
    const mark: PaintMark = {
      generation: generationRef.current,
      mutation: mutationRef.current,
      view: `${activeSheetRef.current}:${zoomRef.current}`,
    };
    const painted = paintMarkRef.current;
    if (painted && covers(painted, mark)) return Promise.resolve(true);
    return new Promise<boolean>((resolve) => {
      const waiter = {
        mark,
        resolve: (painted: boolean) => {
          clearTimeout(timer);
          resolve(painted);
        },
      };
      const timer = setTimeout(() => {
        paintWaitersRef.current = paintWaitersRef.current.filter((entry) => entry !== waiter);
        resolve(false);
      }, PAINT_SETTLE_MS);
      paintWaitersRef.current.push(waiter);
    });
  }, []);

  // read the focused cell's editable text for the name box + formula bar; reruns
  // as the selection moves or the workbook mutates.
  useEffect(() => {
    const handle = handleRef.current;
    if (!handle || !selection || !sheetInfo) {
      setFocusedCell(null);
      return;
    }
    try {
      setFocusedCell(editableCell(handle, activeSheet, selection.focus.row, selection.focus.col, conventions));
    } catch {
      setFocusedCell(null);
    }
  }, [selection, sheetInfo, activeSheet, revision, conventions]);

  // clear a stuck drag if the mouse is released outside the grid.
  useEffect(() => {
    const stop = () => {
      draggingRef.current = false;
      setDragging(false);
    };
    window.addEventListener('mouseup', stop);
    return () => window.removeEventListener('mouseup', stop);
  }, []);

  // rebuilt from the live frame so the offscreen mirror never lags a mutation;
  // the visible window is small, so a rebuild per paint frame is cheap enough.
  const a11yGrid = useMemo(() => {
    if (!frame || !sheetInfo) return null;
    return buildA11yGrid(frame, selection, sheetInfo.sheetNames[activeSheet] ?? '', {
      gridLabel: t('a11y.gridLabel'),
      rowHeaderLabel: t('a11y.rowHeaderLabel'),
      columnHeaderLabel: t('a11y.columnHeaderLabel'),
      cellLabel: t('a11y.cellLabel'),
      cellLabelSelected: t('a11y.cellLabelSelected'),
      emptyCellLabel: t('a11y.emptyCellLabel'),
      emptyCellLabelSelected: t('a11y.emptyCellLabelSelected'),
    });
  }, [frame, selection, sheetInfo, activeSheet, t]);

  // preventScroll everywhere: the sticky overlay host sits below the full-height
  // canvas in flow, so a plain focus() scrolls the grid to bring it into view.
  const focusContainer = useCallback(() => {
    scrollRef.current?.focus({ preventScroll: true });
  }, []);

  // focus the in-cell editor when it opens, without scrolling the grid.
  useEffect(() => {
    if (editing) editorInputRef.current?.focus({ preventScroll: true });
  }, [editing]);

  const resetSheetView = useCallback(() => {
    pendingSheetViewRef.current = true;
    setSelection(selectionAt({ row: 0, col: 0 }));
    setSelectedChart(null);
    cancelChartResize();
    setChartPreview(null);
    dropDrafts();
    setCapturedFormat(null);
    paintSourceRef.current = null;
    setRenaming(null);
  }, [setSelection, setSelectedChart, cancelChartResize, dropDrafts, setCapturedFormat, setRenaming]);

  // fold a mutation result back into state and queue a repaint. re-reads the
  // pending proposals because structural ops and undo/redo can drop them.
  const applyResult = useCallback(
    (result: EditResult, resetView = false) => {
      if (result.applied) {
        cellClipboard.changed();
        setRefusal(null);
      }
      mutationRef.current += 1;
      const tab = renamingRef.current;
      if (tab !== null && (tab !== result.sheetInfo.activeSheet ||
        sheetInfoRef.current?.sheetNames[tab] !== result.sheetInfo.sheetNames[tab])) setRenaming(null);
      setSheetInfo(result.sheetInfo);
      if (resetView) {
        resetSheetView();
        showRejected(result.sheetInfo.activeSheet);
      }
      setRevision((r) => r + 1);
      refreshProposals();
      if (result.applied) {
        notifyDocumentChange(handleRef.current!);
        onChangeRef.current?.();
      }
    },
    [refreshProposals, cellClipboard, notifyDocumentChange, resetSheetView, showRejected, setRenaming]
  );

  const applyReplaceResult = useCallback(
    (result: XlsxEditResult) => {
      const handle = handleRef.current;
      if (!handle || !result.ok) return;
      if (result.applied) {
        cellClipboard.changed();
        setRefusal(null);
      }
      mutationRef.current += 1;
      setSheetInfo(handle.sheetInfo());
      setRevision((r) => r + 1);
      refreshProposals();
      if (result.applied) {
        notifyDocumentChange(handle);
        onChangeRef.current?.();
      }
    },
    [refreshProposals, cellClipboard, notifyDocumentChange]
  );

  const openReplaceDialog = useCallback(() => {
    const handle = handleRef.current;
    const sheetId = sheetInfo?.sheetIds[activeSheet];
    const selected = selectionRef.current;
    if (!handle || !sheetId || !selected) {
      setReplaceTarget(null);
      setReplaceOpen(true);
      return;
    }
    const range = normalizeRange(selected);
    const from = handle.cell(activeSheet, range.top, range.left).a1;
    const to = handle.cell(activeSheet, range.bottom, range.right).a1;
    setReplaceTarget({
      sheetId,
      range: {
        kind: 'rowCol',
        start: { row: range.top, col: range.left },
        end: { row: range.bottom, col: range.right },
      },
      label: from === to ? from : `${from}:${to}`,
      activeCell: { row: selected.anchor.row, col: selected.anchor.col },
      sheets: withSheetCatalog(sheetInfo.sheetIds.map((id, index) => ({
        sheetId: id,
        name: sheetInfo.sheetNames[index] ?? id,
      })), handle.readCells({ ranges: [] })),
    });
    setReplaceOpen(true);
  }, [sheetInfo, activeSheet]);

  const replaceApi = useMemo<ReplaceDialogApi>(() => ({
    version: () => handleRef.current?.version() ?? '',
    find: (request): XlsxFindResult => {
      const handle = handleRef.current;
      if (!handle) throw new Error('The editor is not ready.');
      return handle.findText(request);
    },
    reveal: (cell) => {
      const handle = handleRef.current;
      if (!handle) return;
      const sheet = handle.sheetInfo().sheetIds.indexOf(cell.sheetId);
      if (sheet < 0) return;
      selectCells(sheet, selectionAt({ row: cell.row, col: cell.col }));
    },
    validate: (request): XlsxValidationResult => {
      const handle = handleRef.current;
      if (!handle) throw new Error('The editor is not ready.');
      return handle.validateEdits(request);
    },
    apply: (request): XlsxEditResult => {
      const handle = handleRef.current;
      if (!handle) throw new Error('The editor is not ready.');
      return handle.applyEdits(request);
    },
  }), [selectCells]);

  // before a command runs, an arrow burst lands and a composition ends.
  inputHooksRef.current = {
    seal() {
      if (chartDragRef.current) return { refused: 'gesture-active' };
      flushNudgeRef.current();
      const composition = compositionRef.current;
      if (!composition) return {};
      if (composition.source === 'cell') {
        suppressBlurRef.current = true;
        editorInputRef.current?.blur();
        suppressBlurRef.current = false;
      } else {
        suppressFormulaBlurRef.current = true;
        formulaInputRef.current?.blur();
        suppressFormulaBlurRef.current = false;
      }
      return { composition: composition.done };
    },
    sync() {
      const draft = coordinator.draft;
      const input = draft?.source === 'cell' ? editorInputRef.current : formulaInputRef.current;
      if (draft && input && input.value !== draft.value) {
        coordinator.setDraft({ ...draft, value: input.value });
      }
    },
    write(draft) {
      const handle = handleRef.current;
      if (!handle) return false;
      if (readOnlyRef.current) return true;
      try {
        const current = (conventions = draft.formatConventions) =>
          editableCell(handle, draft.sheet, draft.row, draft.col, conventions).input;
        if (current() === draft.value) return true;
        const source = draft.source === 'cell' ? 'cell-editor' : 'formula-bar';
        const gated = gateOutcome(gateWrites(editGate, handle, draft.sheet,
          [{ row: draft.row, col: draft.col, input: draft.value }], source, t('commands.reasons.hostRefused'),
          t('commands.reasons.hostStarting')));
        if (!Array.isArray(gated)) return gated;
        const [{ input }] = gated;
        const conventions = draft.formatConventions && writtenConventions(draft.formatConventions, input === draft.value);
        if (current(conventions) !== input) {
          applyResult(handle.editCell(draft.sheet, draft.row, draft.col, input,
            conventions && { formatConventions: conventions }));
        }
        return true;
      } catch (e) {
        reportEditFailure(e);
        return isSheetProtectedError(e) ? new XlsxCommandAdmissionError('sheet-protected') : false;
      }
    },
    close(draft) {
      if (draft.source === 'formula') {
        setFormulaDraft(null);
        return;
      }
      const focused = document.activeElement === editorInputRef.current;
      suppressBlurRef.current = true;
      editorInputRef.current?.blur();
      suppressBlurRef.current = false;
      setEditing(null);
      if (focused) focusContainer();
    },
    restore(draft) {
      if (draft.sheet !== activeSheetRef.current) return false;
      showDraft(draft);
      return true;
    },
  };

  hasRejectedRef.current = () =>
    coordinator.rejected.some((entry) => entry.generation === generationRef.current);

  settlePendingEditsRef.current = () => {
    if (!handleRef.current) return false;
    flushNudgeRef.current();
    chartDragRef.current = null;
    cancelChartResize();
    setChartPreview(null);
    setDragging(false);
    return coordinator.settle();
  };

  const selectedRangeA1 = useCallback(
    (target: Selection): string | null => {
      const handle = handleRef.current;
      if (!handle) return null;
      const range = normalizeRange(target);
      const from = handle.cell(activeSheet, range.top, range.left).a1;
      const to = handle.cell(activeSheet, range.bottom, range.right).a1;
      return `${from}:${to}`;
    },
    [activeSheet]
  );

  const limits = useCallback((): SelectionLimits => {
    return deriveLimits(
      frameRef.current,
      (scrollRef.current?.clientHeight ?? 0) / zoom
    );
  }, [zoom]);

  // map a viewport-local pointer event to a sheet cell via the frame geometry.
  const pointToCell = useCallback(
    (clientX: number, clientY: number): CellAddr | null => {
      const canvas = canvasRef.current;
      const grid = frameRef.current?.grid;
      if (!canvas || !grid) return null;
      const rect = canvas.getBoundingClientRect();
      return cellAtPoint(grid, (clientX - rect.left) / zoom, (clientY - rect.top) / zoom);
    },
    [zoom]
  );

  const fillPreviewRect = useCallback((range: CellRange) => {
    const currentGrid = frameRef.current?.grid;
    if (!currentGrid) return null;
    const rect = rangeRect(currentGrid, range);
    return rect ? scaledRect(rect, zoomRef.current) : null;
  }, []);

  // tile the selection into the dragged rectangle as one engine undo step.
  // a refusal leaves workbook and selection untouched and only reports why.
  const fillSelection = useCallback(
    (source: CellRange, destination: CellRange) => {
      const handle = handleRef.current;
      if (!handle || readOnlyRef.current) return;
      const sheet = activeSheetRef.current;
      void coordinator.input(() => {
        if (handleRef.current !== handle || readOnlyRef.current) return;
        try {
          const from = handle.cell(sheet, source.top, source.left).a1;
          const sourceEnd = handle.cell(sheet, source.bottom, source.right).a1;
          const end = handle.cell(sheet, destination.bottom, destination.right).a1;
          applyResult(handle.fillRange(sheet, from === sourceEnd ? from : `${from}:${sourceEnd}`, `${from}:${end}`));
          return true;
        } catch (error) {
          setRefusal(isSheetProtectedError(error)
            ? { code: 'sheet-protected' }
            : { message: error instanceof Error ? error.message : String(error) });
          return true;
        }
      });
    },
    [applyResult, coordinator]
  );

  // which chart a pointer event lands on. containment runs over the regions the
  // painted frame published, engine geometry, engine clipping, engine paint
  // order, so no geometry is rebuilt here and the answer cannot drift from the
  // pixels by a scroll frame or a mutation the canvas has not drawn yet.
  const pointToChart = useCallback((clientX: number, clientY: number): ChartRegion | null => {
    const canvas = canvasRef.current;
    const painted = paintedRef.current;
    if (!canvas || !painted) return null;
    const rect = canvas.getBoundingClientRect();
    return chartRegionAtPoint(
      painted.frame.charts,
      (clientX - rect.left) / painted.zoom,
      (clientY - rect.top) / painted.zoom
    );
  }, []);

  const selectedChartRegion = useMemo(
    () =>
      selectedChart
        ? (frame?.charts?.find((chart) => chart.id === selectedChart.id) ?? null)
        : null,
    [frame, selectedChart]
  );

  // a selected chart that scrolled out of the painted frame has no outline to
  // show, so drop it rather than leave an invisible selection swallowing keys.
  useEffect(() => {
    if (!selectedChart || !frame) return;
    if (frame.charts?.some((chart) => chart.id === selectedChart.id)) return;
    // land what the burst already earned before the selection goes away, and
    // drop any armed drag with it.
    flushNudgeRef.current();
    chartDragRef.current = null;
    cancelChartResize();
    setChartPreview(null);
    setSelectedChart(null);
  }, [frame, selectedChart, cancelChartResize]);

  // slide a chart through the engine's edit path, so the new anchor is
  // undoable and reaches the drawing part on save.
  const moveChartBy = useCallback(
    (id: string, dx: number, dy: number) => {
      const handle = handleRef.current;
      if (!handle || readOnly || (dx === 0 && dy === 0)) return;
      const sheet = activeSheet;
      void coordinator.input(() => {
        if (handleRef.current !== handle || readOnlyRef.current) return;
        try {
          applyResult(handle.moveChart(sheet, id, dx, dy));
          return true;
        } catch (e) {
          reportEditFailure(e);
          return false;
        }
      });
    },
    [activeSheet, applyResult, readOnly, coordinator, reportEditFailure]
  );

  // resize the selected chart's anchor as one undoable edit. every pointer
  // gesture lands exactly one call here, so one drag is one undo step.
  const resizeChartBy = useCallback(
    (edges: ChartResizeEdges) => {
      const handle = handleRef.current;
      const chart = selectedChartRef.current;
      if (!handle || !chart || readOnly ||
        (edges.left === 0 && edges.top === 0 && edges.right === 0 && edges.bottom === 0)) return;
      const sheet = activeSheet;
      void coordinator.input(() => {
        if (handleRef.current !== handle || readOnlyRef.current) return;
        try {
          applyResult(handle.resizeChart(sheet, chart.id, edges));
          return true;
        } catch (e) {
          reportEditFailure(e);
          return false;
        }
      });
    },
    [activeSheet, applyResult, readOnly, coordinator, reportEditFailure]
  );
  resizeChartRef.current = resizeChartBy;

  // land a run of arrow nudges as one edit. key repeat fires as fast as the os
  // pleases and every move is a whole-workbook semantic sync, so presses only
  // accumulate a local delta and preview it; the burst lands once it settles.
  const flushNudge = useCallback(() => {
    if (nudgeTimerRef.current != null) {
      clearTimeout(nudgeTimerRef.current);
      nudgeTimerRef.current = null;
    }
    const pending = nudgeRef.current;
    nudgeRef.current = null;
    setNudgeOffset(null);
    if (!pending) return;
    moveChartBy(pending.id, pending.dx, pending.dy);
  }, [moveChartBy]);

  flushNudgeRef.current = flushNudge;

  const nudgeChart = useCallback((id: string, dx: number, dy: number) => {
    const pending = nudgeRef.current;
    if (pending && pending.id !== id) flushNudgeRef.current();
    const base = nudgeRef.current ?? { id, dx: 0, dy: 0 };
    const next = { id, dx: base.dx + dx, dy: base.dy + dy };
    nudgeRef.current = next;
    setNudgeOffset({ x: next.dx, y: next.dy });
    if (nudgeTimerRef.current != null) clearTimeout(nudgeTimerRef.current);
    nudgeTimerRef.current = setTimeout(() => {
      nudgeTimerRef.current = null;
      // a burst that returns to where it started is not an edit.
      const settled = nudgeRef.current;
      nudgeRef.current = null;
      setNudgeOffset(null);
      if (settled && (settled.dx !== 0 || settled.dy !== 0)) {
        moveChartByRef.current(settled.id, settled.dx, settled.dy);
      }
    }, CHART_NUDGE_SETTLE_MS) as unknown as number;
  }, []);

  const moveChartByRef = useRef(moveChartBy);
  moveChartByRef.current = moveChartBy;

  // commit a chart drag on release, as one edit for the whole gesture. a drag
  // the window loses (focus leaves mid-gesture) is dropped, not committed
  // later against whatever the pointer has since moved over.
  useEffect(() => {
    const commit = (event: MouseEvent) => {
      const drag = chartDragRef.current;
      // any release ends the gesture; only a primary one lands it, so a
      // non-primary release cannot leave the drag armed for a later mouseup.
      chartDragRef.current = null;
      setChartPreview(null);
      if (!drag || event.button !== 0) return;
      moveChartBy(
        drag.id,
        (event.clientX - drag.clientX) / zoom,
        (event.clientY - drag.clientY) / zoom
      );
    };
    const cancel = () => {
      chartDragRef.current = null;
      setChartPreview(null);
      flushNudgeRef.current();
    };
    window.addEventListener('mouseup', commit);
    window.addEventListener('blur', cancel);
    return () => {
      window.removeEventListener('mouseup', commit);
      window.removeEventListener('blur', cancel);
    };
  }, [moveChartBy, zoom]);

  // on unmount this only stops the timer: cleanups run in hook order, so the
  // open effect above has already disposed the workbook and a flush here would
  // find no handle to move a chart on. an unfinished burst is dropped.
  useEffect(
    () => () => {
      if (nudgeTimerRef.current != null) clearTimeout(nudgeTimerRef.current);
      nudgeTimerRef.current = null;
      nudgeRef.current = null;
    },
    []
  );

  const openEditor = useCallback(
    (seed?: string) => {
      const handle = handleRef.current;
      const selection = selectionRef.current;
      if (!handle || !selection || readOnly) return;
      const { row, col } = mergeAnchorCell(selection.focus, merges());
      if (!cellEditable(row, col)) return;
      let value = seed ?? '';
      if (seed === undefined) {
        try {
          value = editableCell(handle, activeSheetRef.current, row, col, conventions).input;
        } catch {
          value = '';
        }
      }
      setEditing({ row, col, value });
      coordinator.setDraft(draftFor('cell', row, col, value));
    },
    [selectionRef, activeSheetRef, readOnly, coordinator, draftFor, cellEditable, conventions]
  );

  // commit the open editor, optionally stepping the selection like excel. the
  // write lands in input order; a write that fails keeps the editor open.
  /** False when the write was refused and the editor stays open on its cell. */
  const commitEditor = useCallback(
    (move?: Direction, to: EventTarget | null = null): boolean => {
      if (!handleRef.current || !editing || readOnly) return true;
      const { row, col, value } = editing;
      const live = coordinator.draft;
      const draft =
        live?.source === 'cell' && live.row === row && live.col === col
          ? live
          : draftFor('cell', row, col, value);
      if (!coordinator.submit(draft)) return false;
      const left = leavesEditor(to, rootRef.current, commandController);
      suppressBlurRef.current = !left;
      setEditing(null);
      const base = selectionAt({ row, col });
      setSelection(move ? moveFocus(base, move, { limits: limits(), hidden: selectionHidden(frameRef.current?.grid), merges: merges() }) : base);
      if (!left) focusContainer();
      showRejected(activeSheetRef.current);
      return true;
    },
    [editing, limits, focusContainer, readOnly, coordinator, draftFor, showRejected]
  );

  const cancelEditor = useCallback(() => {
    suppressBlurRef.current = true;
    const draft = coordinator.draft;
    if (draft?.source === 'cell') coordinator.discard(draft);
    coordinator.setDraft(null);
    setEditing(null);
    focusContainer();
    showRejected(activeSheetRef.current);
  }, [focusContainer, coordinator, showRejected]);

  const rowsForSelection = useCallback((handle: WorkbookHandle, sheet: number, range: CellRange) => {
    const painted = paintedRef.current;
    if (painted?.sheet !== sheet || painted.handle !== handle) return undefined;
    return selectionHidden(painted.frame.grid).workbookRows(handle, sheet, range, painted.version);
  }, []);

  const captureTarget = useCallback(() => {
    const handle = handleRef.current;
    const selection = selectionRef.current;
    if (!handle || !selection) return null;
    return { handle, sheet: activeSheetRef.current, range: normalizeRange(selection) };
  }, [selectionRef, activeSheetRef]);

  /** The writes clearing `target` once plugins allowed them, or null when refused. */
  const gatedClear = useCallback(
    ({ handle, sheet, range }: CellTarget, source: 'clear-key' | 'cut'): CellInputEdit[] | null => {
      const runs = source === 'clear-key' ? rowsForSelection(handle, sheet, range) : undefined;
      if (runs?.length === 0) return null;
      const edits = clearedCells(range, () => handle.selectionData(sheet, 0, 0, 'usedRange').usedRange, runs);
      if (!edits) { setError(t('editor.clearExceedsLimit')); return null; }
      if (runs && !edits.length) return null;
      const cleared = gateOutcome(gateClear(editGate, handle, sheet, edits, t('commands.reasons.hostRefused'),
        t('commands.reasons.hostStarting'),
        source === 'cut' ? { tooMany: t('commands.reasons.tooManyToCheck', { limit: GATE_CELL_LIMIT }) } : undefined));
      return Array.isArray(cleared) ? cleared : null;
    },
    [t, gateOutcome, editGate, rowsForSelection]
  );

  // an input write clearing `target`, while its workbook is still open and writable.
  const writeClear = useCallback(
    (target: CellTarget) => {
      const { handle, sheet } = target;
      if (handleRef.current !== handle || readOnlyRef.current) return;
      try {
        const cleared = gatedClear(target, 'clear-key');
        if (!cleared) return;
        applyResult(handle.editCells(sheet, cleared));
        return true;
      } catch (e) {
        reportEditFailure(e);
        return false;
      }
    },
    [applyResult, gatedClear, reportEditFailure]
  );

  const clearCells = useCallback(() => {
    const target = captureTarget();
    if (target && !readOnly) void coordinator.input(() => writeClear(target));
  }, [captureTarget, writeClear, readOnly, coordinator]);

  /** The range and cells a copy of `target` takes; a selection reaching the sheet edge stops at its used range. */
  const copiedCells = ({ handle, sheet, range: selected }: CellTarget) => {
    const range = copiedRange(selected, () => handle.selectionData(sheet, 0, 0, 'usedRange').usedRange);
    const from = handle.cell(sheet, range.top, range.left).a1;
    const to = handle.cell(sheet, range.bottom, range.right).a1;
    return { range, cells: handle.rangeCells(sheet, `${from}:${to}`) };
  };

  const copyTarget = useCallback(async (target: CellTarget, cut = false) => {
    const { handle, sheet } = target;
    const token = cellClipboard.begin();
    try {
      const { range, cells } = copiedCells(target);
      let source: Pick<CellCapture, 'sheetKey' | 'version' | 'block'> = {};
      try {
        source = {
          sheetKey: sheetListRef.current?.keys[sheet], version: handle.version(),
          block: selectedBlock(target.range, handle.selectionData(sheet, range.top, range.left, 'merge').merge),
        };
      } catch { /* a copy without them pastes as text */ }
      const marked = !cut && typeof ClipboardItem === 'function' && typeof navigator.clipboard.write === 'function';
      if (marked) await navigator.clipboard.write([new ClipboardItem({
        'text/plain': new Blob([toTsv(cells)], { type: 'text/plain' }), 'text/html': clipboardMarker(token, toTsv(cells)),
      })]);
      else await navigator.clipboard.writeText(toTsv(cells));
      if (marked && handleRef.current === handle) {
        cellClipboard.capture(token, { owner: handle, sheet, ...source, range, cells, cut: false }, marked);
      }
      return true;
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
      return false;
    }
  }, [cellClipboard]);

  const copySelection = useCallback(async () => {
    const target = captureTarget();
    if (target) await copyTarget(target);
  }, [captureTarget, copyTarget]);

  // a cut runs after the input before it, asks plugins about the cells it clears, and only then
  // writes the clipboard and clears them; a refusal leaves both as they were. With no input
  // waiting it all happens in the gesture; behind waiting input the clipboard write starts in the
  // gesture with its text to come, where the browser offers that, else it runs once the cut does.
  const cutSelection = useCallback(() => {
    const target = captureTarget();
    if (!target) return;
    if (readOnly) { void copyTarget(target, true); return; }
    const escapes = cellClipboard.escaped;
    const current = () => cellClipboard.escaped === escapes && handleRef.current === target.handle && !readOnlyRef.current;
    const decide = (): { cleared: CellInputEdit[]; text: string } | null => {
      try {
        const cleared = current() ? gatedClear(target, 'cut') : null;
        if (!cleared) return null;
        const { cells } = copiedCells(target);
        if (holdsPicture(cells)) {
          setRefusal({ message: t('commands.reasons.editUnsupportedCellPicture') });
          return null;
        }
        return { cleared, text: toTsv(cells) };
      } catch (e) {
        setError(e instanceof Error ? e.message : String(e));
        return null;
      }
    };
    const writeText = (text: string): Promise<void> => {
      try {
        return navigator.clipboard.writeText(text);
      } catch (e) {
        return Promise.reject(e);
      }
    };
    const clear = async (written: Promise<void>, cleared: CellInputEdit[]) => {
      try {
        await written;
      } catch (e) {
        setError(e instanceof Error ? e.message : String(e));
        return;
      }
      if (!current()) return;
      try {
        applyResult(target.handle.editCells(target.sheet, cleared));
        return true;
      } catch (e) {
        reportEditFailure(e);
        return false;
      }
    };
    if (!coordinator.pending) {
      const decided = decide();
      if (!decided) return;
      cellClipboard.begin();
      const written = writeText(decided.text);
      void written.catch(() => {});
      void coordinator.input(() => clear(written, decided.cleared));
      return;
    }
    let resolve!: (blob: Blob) => void;
    let reject!: (error: unknown) => void;
    const payload = new Promise<Blob>((done, fail) => { resolve = done; reject = fail; });
    void payload.catch(() => {});
    let write: Promise<void> | null = null;
    if (typeof ClipboardItem === 'function' && typeof navigator.clipboard?.write === 'function') {
      try {
        write = navigator.clipboard.write([new ClipboardItem({ 'text/plain': payload })]);
        void write.catch(() => {});
      } catch {
        write = null;
      }
    }
    void coordinator.input(async () => {
      const decided = decide();
      if (!decided) {
        reject(new Error('The cut was refused'));
        return;
      }
      cellClipboard.begin();
      if (write) resolve(new Blob([decided.text], { type: 'text/plain' }));
      return clear(write ?? writeText(decided.text), decided.cleared);
    });
  }, [captureTarget, cellClipboard, copyTarget, gatedClear, applyResult, readOnly, coordinator, reportEditFailure, t]);

  const pasteSelection = useCallback((plain = false) => {
    const handle = handleRef.current;
    const current = selectionRef.current;
    const selection = current && anchorSelection(current, workbookSelectionMerges(handle, activeSheetRef.current));
    if (!handle || !selection || readOnly) return Promise.resolve();
    if (selection !== current) setSelection(selection);
    const accepted = cellClipboard.current;
    const reading = (async () => {
      try {
        const data = await readCellClipboard();
        return plain ? { text: data.text, html: null } : data;
      } catch (e) {
        setError(e instanceof Error ? e.message : String(e));
        return null;
      }
    })();
    const sheet = activeSheetRef.current;
    const r = normalizeRange(selection);
    return coordinator.input(async () => {
      const data = await reading;
      if (data === null || readOnlyRef.current || handleRef.current !== handle) return;
      try {
        const { text, html } = data;
        const pasted = cellClipboard.paste(handle, text, r, html, sheet, accepted);
        const grid = pasted ? [] : parseCellClipboardText(text);
        if (!pasted && grid.length === 0) return;
        const edits: CellInputEdit[] = pasted?.edits ?? [];
        let width = 1;
        if (!pasted) grid.forEach((rowArr, dr) => {
          width = Math.max(width, rowArr.length);
          rowArr.forEach((input, dc) => edits.push({ row: r.top + dr, col: r.left + dc, input }));
        });
        const gated = gatePaste(editGate, handle, sheet, edits, t('commands.reasons.hostRefused'),
          t('commands.reasons.hostStarting'), t('commands.reasons.tooManyToCheck', { limit: GATE_CELL_LIMIT }));
        if (!('edits' in gated)) {
          gateOutcome(gated);
          return;
        }
        const { edits: written, unasked } = gated;
        const catalog = () => {
          try { return handle.sheetInfo(); } catch { return null; }
        };
        const info = pasted?.sheetKey === undefined ? null : catalog();
        const copy = pasted?.sheetKey !== undefined && info && copyRangeStep(pasted, written,
          info.sheetIds[followSheets(sheetListRef.current, info, sharedRef.current).keys.indexOf(pasted.sheetKey)],
          info.sheetIds[sheet], unasked, formatsGate(editGate, info.sheetIds[sheet], written.length - unasked.length),
          (step) => !editGate.gatesEdits() || pastesWholeBlock(handle, info.sheetIds, step));
        if (copy && pasted?.version) {
          const expectVersion = handle.version();
          const paste = prepareRangePaste(handle, handle, info.sheetIds, copy.step, copy.inputs, pasted.version, expectVersion);
          const pinned = Reflect.get(handle, Symbol.for('@betteroffice/xlsx/calculationContextSet')) === true;
          const apply = (attempt: typeof copy.step) => handle.applyEdits({ expectVersion, steps: [attempt],
            ...(pinned ? {} : { calculation: { nowSerial: localNowSerial(Date.now()) } }) });
          let result = apply(paste.steps[0]);
          if (!result.ok && paste.steps.length > 1) result = apply(paste.steps[1]);
          if (result.ok) {
            paste.committed(result.version);
            applyResult({ applied: result.applied, sheetInfo: handle.sheetInfo() });
          } else applyResult(handle.editCells(sheet, written));
        } else applyResult(handle.editCells(sheet, written));
        if (selectionRef.current === selection && activeSheetRef.current === sheet) {
          setSelection({
            anchor: { row: r.top, col: r.left },
            focus: { row: pasted?.bottom ?? r.top + grid.length - 1, col: pasted?.right ?? r.left + width - 1 },
          });
        }
        return true;
      } catch (e) {
        reportEditFailure(e);
        return false;
      }
    });
  }, [selectionRef, activeSheetRef, applyResult, readOnly, coordinator, setSelection, cellClipboard, gateOutcome, editGate, t, reportEditFailure]);

  useEffect(() => {
    const handle = handleRef.current;
    if (!handle || !selection || !capturedFormat || dragging || readOnly) return;
    const normalized = normalizeRange(selection);
    const key = `${activeSheet}:${normalized.top}:${normalized.left}:${normalized.bottom}:${normalized.right}`;
    if (key === paintSourceRef.current) return;
    const range = selectedRangeA1(selection);
    if (!range) return;
    const sheet = activeSheet;
    const format = capturedFormat;
    setCapturedFormat(null);
    paintSourceRef.current = null;
    void coordinator.input(() => {
      if (handleRef.current !== handle || readOnlyRef.current) return;
      try {
        applyResult(handle.applyFormat(sheet, range, format));
        focusContainer();
        return true;
      } catch (e) {
        reportEditFailure(e);
        return false;
      }
    });
  }, [
    selection,
    capturedFormat,
    dragging,
    activeSheet,
    selectedRangeA1,
    applyResult,
    focusContainer,
    readOnly,
    coordinator,
    reportEditFailure,
  ]);

  const deliverSave = useCallback(
    (bytes: Uint8Array) => {
      if (onSave) onSave(bytes);
      setRefusal((shown) => shown?.code === 'command-failed' ? null : shown);
      if (downloadOnSave ?? !onSave) downloadBytes(bytes, fileName ?? 'workbook.xlsx', XLSX_MIME);
    },
    [onSave, fileName, downloadOnSave]
  );
  hostPointRef.current = (clientX, clientY) => {
    const painted = paintedRef.current;
    if (!painted?.handle || painted.handle !== handleRef.current) return null;
    return positionAtPoint(painted.frame, painted.sheet, canvasRef.current, clientX, clientY);
  };

  // draw the current scroll window to png with the editor's painter and download it.
  const exportPng = useCallback(async () => {
    const handle = handleRef.current;
    const scroll = scrollRef.current;
    if (!handle || !scroll) throw new Error('the workbook is not open');
    const target = {
      sheet: activeSheetRef.current,
      viewport: {
        x: scroll.scrollLeft / zoom,
        y: scroll.scrollTop / zoom,
        width: scroll.clientWidth / zoom,
        height: scroll.clientHeight / zoom,
      },
    };
    const fonts = await inThreadExportFaces(openedFonts, handle.renderPngFonts(target), defaultFonts, target);
    const png = await handle.renderPng(target, { fonts });
    downloadBytes(png, pngName(fileName), 'image/png');
  }, [activeSheetRef, defaultFonts, fileName, openedFonts, zoom]);

  // commit the formula bar draft to the focused cell.
  /** False when the write was refused and the formula bar keeps the draft. */
  const commitFormula = useCallback(
    (move?: Direction): boolean => {
      const draft = coordinator.draft;
      if (!handleRef.current || draft?.source !== 'formula' || readOnly) return true;
      if (!coordinator.submit(draft)) return false;
      setFormulaDraft(null);
      if (move) setSelection((prev) => (prev ? moveFocus(prev, move, { limits: limits(), hidden: selectionHidden(frameRef.current?.grid),
        merges: merges() }) : prev));
      showRejected(activeSheetRef.current);
      return true;
    },
    [coordinator, limits, readOnly, showRejected]
  );

  // grid-level keyboard: command shortcuts belong to the editor's dispatcher,
  // clipboard keys stay here, then the pure selection reducer.
  const onKeyDown = useCallback(
    (e: React.KeyboardEvent) => {
      const handle = handleRef.current;
      if (!handle || !selection || !sheetInfo || editing || fromPlugin(e)) return;
      if (commandController.claimsKey(e)) return;
      const mod = e.metaKey || e.ctrlKey;

      // a selected chart owns the keyboard: arrows nudge it, escape drops it,
      // and nothing else reaches the cells hidden behind it, the grid overlay
      // is suppressed while it is selected, so a delete or a keystroke there
      // would edit a target the user cannot see.
      if (selectedChart) {
        if (e.key === 'Escape') {
          // escape cancels the whole gesture, pointer or keyboard: an armed
          // drag must not land a move the user just abandoned.
          chartDragRef.current = null;
          cancelChartResize();
          setChartPreview(null);
          nudgeRef.current = null;
          setNudgeOffset(null);
          if (nudgeTimerRef.current != null) {
            clearTimeout(nudgeTimerRef.current);
            nudgeTimerRef.current = null;
          }
          setSelectedChart(null);
          e.preventDefault();
          return;
        }
        const nudge = mod ? undefined : CHART_NUDGE_KEYS[e.key];
        if (nudge) {
          const step = CHART_NUDGE_PX * (e.shiftKey ? CHART_NUDGE_MULTIPLIER : 1);
          if (!readOnly && selectedChart.movable) {
            nudgeChart(selectedChart.id, nudge[0] * step, nudge[1] * step);
          }
          e.preventDefault();
        }
        return;
      }

      const clipboard = commandController.clipboardKey(e);
      if (clipboard) {
        if (clipboard === 'copy') void copySelection();
        else if (clipboard === 'cut') cutSelection();
        else void pasteSelection(clipboard === 'pastePlainText');
        e.preventDefault();
        return;
      }

      const request = selectionDataRequest(e);
      let data: SelectionData | undefined;
      try {
        data = request ? handle.selectionData(activeSheetRef.current, selection.focus.row,
          selection.focus.col, request === 'region' ? undefined : request) : undefined;
      } catch (error) {
        if (request !== 'usedRange' && request !== 'rowEnd') throw error;
        e.preventDefault();
        return;
      }
      const action = selectionKeyReducer(
        selection,
        {
          key: e.key,
          shiftKey: e.shiftKey,
          metaKey: e.metaKey,
          ctrlKey: e.ctrlKey,
          altKey: e.altKey,
        },
        limits(),
        data,
        selectionHidden(frameRef.current?.grid),
        merges()
      );
      switch (action.type) {
        case 'move':
          setSelection(action.selection);
          revealCell(activeSheetRef.current, action.selection.focus.row, action.selection.focus.col, 'nearest',
            () => selectionRef.current === action.selection);
          e.preventDefault();
          break;
        case 'startEdit':
          openEditor(action.initialInput);
          e.preventDefault();
          break;
        case 'clear':
          clearCells();
          e.preventDefault();
          break;
        case 'none':
          break;
      }
    },
    [
      selection,
      sheetInfo,
      editing,
      limits,
      copySelection,
      pasteSelection,
      cutSelection,
      openEditor,
      clearCells,
      selectedChart,
      nudgeChart,
      revealCell,
      readOnly,
    ]
  );

  /** Commits the open draft before the grid takes a press; false, refocusing the draft, when it was refused. */
  const keepRefusedDraft = useCallback((dismissesEditor: boolean): boolean => {
    if (dismissesEditor) {
      if (commitEditor()) return true;
      editorInputRef.current?.focus();
      return false;
    }
    if (coordinator.draft?.source !== 'formula' || commitFormula()) return true;
    formulaInputRef.current?.focus();
    return false;
  }, [commitEditor, commitFormula, coordinator]);

  /**
   * A press on a header label selects that whole track; shift extends from the
   * anchor's track. It writes the selection directly instead of going through
   * `setSelection`: that helper snaps anchors into merged cells, which would
   * move the anchor off the pressed header and widen a later shift-extend, and
   * the track's first cell is already on screen, so nothing should scroll.
   */
  const selectHeaderTrack = useCallback(
    (axis: 'col' | 'row', index: number, mode: 'replace' | 'extend') => {
      if (!handleRef.current) return;
      const current = mode === 'extend' ? selectionRef.current : null;
      if (mode === 'extend' && !current) return;
      const anchor = current?.anchor ?? (axis === 'col' ? { row: 0, col: index } : { row: index, col: 0 });
      const track = axis === 'col'
        ? { top: 0, left: Math.min(anchor.col, index), bottom: XLSX_MAX_ROWS - 1,
            right: Math.max(anchor.col, index) }
        : { top: Math.min(anchor.row, index), left: 0,
            bottom: Math.max(anchor.row, index), right: XLSX_MAX_COLUMNS - 1 };
      const next: Selection = {
        anchor,
        focus: axis === 'col' ? { row: 0, col: index } : { row: index, col: 0 },
        range: track,
      };
      if (!settlePendingEditsRef.current()) return;
      setRawSelection(next);
      setSelectedChart(null);
      setCapturedFormat(null);
    },
    [setRawSelection, setSelectedChart, setCapturedFormat]
  );

  /**
   * The corner above the row numbers selects the whole sheet: an explicit
   * range, so the selection is the sheet's own extent rather than the painted
   * window's, and a raw write so no merge snap moves the anchor.
   */
  const selectAll = useCallback(() => {
    if (readOnlyRef.current) return;
    if (!settlePendingEditsRef.current()) return;
    setRawSelection({
      anchor: { row: 0, col: 0 },
      focus: { row: 0, col: 0 },
      range: { top: 0, left: 0, bottom: XLSX_MAX_ROWS - 1, right: XLSX_MAX_COLUMNS - 1 },
    });
    setSelectedChart(null);
    setCapturedFormat(null);
  }, [setRawSelection, setSelectedChart, setCapturedFormat]);

  /**
   * Structural insert/delete for a header track. The batch joins the input
   * FIFO so it lands after every clipboard read and edit accepted before it;
   * with nothing queued it applies in the same turn as a cell edit.
   */
  const applyHeaderOps = useCallback(
    (ops: unknown[]): void => {
      const handle = handleRef.current;
      if (!handle || readOnlyRef.current || editing) return;
      void coordinator.input(() => {
        if (handleRef.current !== handle || readOnlyRef.current) return;
        let version: string | null = null;
        try {
          version = handle.version();
          const result = handle.applyOps(ops);
          if (result.applied) applyResult(result);
        } catch (error) {
          const declined = isEngineTrap(error) ? null : engineStructuralRefusal(error, 'applyOps');
          if (declined && handle.version() === version) {
            setRefusal({ message: t(REFUSAL_CAUSE_KEYS[declined.cause]) });
          } else setError(error instanceof Error ? error.message : String(error));
        }
      });
    },
    [applyResult, editing, coordinator, t]
  );

  /** A committed boundary drag: resize the whole selected run, or one track. */
  const resizeHeaderTrack = useCallback(
    (axis: 'col' | 'row', index: number, size: number, run?: { at: number; count: number }) => {
      if (run && ((axis === 'row' && run.count >= XLSX_MAX_ROWS) || (axis === 'col' && run.count >= XLSX_MAX_COLUMNS))) return;
      const sheet = activeSheetRef.current;
      // the drag is measured in pixels; the engine stores characters and points.
      if (run) {
        // one batch keeps a whole-run drag a single undo step.
        applyHeaderOps(Array.from({ length: run.count }, (_, offset) => axis === 'col'
          ? { type: 'setColWidth', sheet, col: run.at + offset, width: columnWidthFromPx(size) }
          : { type: 'setRowHeight', sheet, row: run.at + offset, height: rowHeightFromPx(size) }));
        return;
      }
      applyHeaderOps(axis === 'col'
        ? [{ type: 'setColWidth', sheet, col: index, width: columnWidthFromPx(size) }]
        : [{ type: 'setRowHeight', sheet, row: index, height: rowHeightFromPx(size) }]);
    },
    [applyHeaderOps]
  );

  const dropChart = useCallback(() => {
    chartDragRef.current = null;
    cancelChartResize();
    setChartPreview(null);
    setSelectedChart(null);
  }, [cancelChartResize, setSelectedChart]);

  const headerHandlers = useMemo<SheetGridHeaderHandlers>(() => ({
    onHeaderPress: dropChart,
    onHeaderMouseDown: (axis, index, event) => {
      if (fromPlugin(event)) return;
      if (readOnlyRef.current) return;
      if (!settlePendingEditsRef.current()) return;
      selectHeaderTrack(axis, index, event.shiftKey ? 'extend' : 'replace');
      // the key listener sits on the scroller, and the bands are its siblings,
      // so a press here leaves focus wherever it was and the next arrow goes
      // nowhere. `preventScroll` keeps the pressed track where it is.
      focusContainer();
    },
    // a drag from an unselected header extends from the anchor the press set;
    // the press already settled any draft, so nothing settles again here.
    onHeaderDragSelect: (axis, index) => {
      if (readOnlyRef.current) return;
      selectHeaderTrack(axis, index, 'extend');
    },
    onHeaderResize: resizeHeaderTrack,
    onSelectAll: selectAll,
  }), [dropChart, selectHeaderTrack, resizeHeaderTrack, selectAll, focusContainer]);

  const headerMenu = useContextMenu({
    // the bands are siblings of the scroller, so their contextmenu never
    // reaches a listener bound to scrollRef; the editor root sees both.
    surface: rootRef,
    subscribe: commandController.store.subscribe,
    resolve: (request) => {
      if (readOnlyRef.current || inPluginChrome(request.target)) return null;
      const band = request.target instanceof Element
        ? request.target.closest<HTMLElement>('[data-testid="xlsx-column-headers"], [data-testid="xlsx-row-headers"]')
        : null;
      if (!band) return null;
      const axis = band.dataset.testid === 'xlsx-column-headers' ? 'col' : 'row';
      const track = request.target instanceof Element
        ? request.target.closest<HTMLElement>('[data-col], [data-row]') : null;
      const index = Number(axis === 'col' ? track?.dataset.col : track?.dataset.row);
      if (!track || !Number.isInteger(index)) return null;
      // select the pressed track so the visible selection matches the menu's target.
      selectHeaderTrack(axis, index, 'replace');
      const sheet = activeSheetRef.current;
      const disabled = !handleRef.current || readOnlyRef.current || editing !== null;
      const structural = (op: Record<string, unknown>) => () => { applyHeaderOps([op]); };
      const entries: OverflowMenuEntry[] = axis === 'col' ? [
        { kind: 'item', id: 'insertColumnsLeft', label: t('commands.insertColumnsLeft'), disabled,
          onSelect: structural({ type: 'insertCols', sheet, at: index, count: 1 }) },
        { kind: 'item', id: 'insertColumnsRight', label: t('commands.insertColumnsRight'), disabled,
          onSelect: structural({ type: 'insertCols', sheet, at: index + 1, count: 1 }) },
        { kind: 'item', id: 'deleteColumns', label: t('commands.deleteColumns'), disabled,
          onSelect: structural({ type: 'deleteCols', sheet, at: index, count: 1 }) },
      ] : [
        { kind: 'item', id: 'insertRowsAbove', label: t('commands.insertRowsAbove'), disabled,
          onSelect: structural({ type: 'insertRows', sheet, at: index, count: 1 }) },
        { kind: 'item', id: 'insertRowsBelow', label: t('commands.insertRowsBelow'), disabled,
          onSelect: structural({ type: 'insertRows', sheet, at: index + 1, count: 1 }) },
        { kind: 'item', id: 'deleteRows', label: t('commands.deleteRows'), disabled,
          onSelect: structural({ type: 'deleteRows', sheet, at: index, count: 1 }) },
      ];
      // freezing reads the frame the bands painted, so the split matches what
      // the user sees rather than a request the editor has not drawn yet.
      const painted = paintedRef.current;
      if (painted?.sheet === sheet) {
        const grid = painted.frame.grid;
        const freeze: XlsxContextFreezeTarget = {
          rows: grid?.frozenRows ?? 0,
          cols: grid?.frozenCols ?? 0,
          index,
          apply: (frozenRows: number, frozenCols: number) => {
            // the menu can outlive a navigation; only the painted sheet is safe.
            if (paintedRef.current?.sheet !== activeSheetRef.current) return;
            applyHeaderOps([{ type: 'setFreezePane', sheet,
              pane: frozenRows === 0 && frozenCols === 0 ? null
                : { rows: frozenRows, cols: frozenCols, top_left: { row: frozenRows, col: frozenCols } } }]);
          },
        };
        // menus.ts owns the view section: freezing to the pressed header and
        // clearing the split.
        const view = xlsxContextMenuSections(
          axis === 'col' ? 'columnHeader' : 'rowHeader',
          commandController.store,
          t,
          freeze
        ).find((section) => section.id === 'view');
        if (view) entries.push(...view.entries.map((entry) =>
          entry.kind === 'item' ? { ...entry, disabled } : entry));
      }
      return {
        label: t(axis === 'col' ? 'editor.columnHeaderMenuLabel' : 'editor.rowHeaderMenuLabel'),
        testId: axis === 'col' ? 'xlsx-column-header-menu' : 'xlsx-row-header-menu',
        entries: () => entries,
      };
    },
  });

  const onMouseDown = useCallback(
    (e: React.MouseEvent) => {
      if (fromPlugin(e)) return;
      // the editor input is a dom overlay above the canvas, so a press inside
      // it is the editor's own, it places a caret, and must not commit, reach
      // a chart painted under it, or move the grid.
      const dismissesEditor = editing != null;
      if (dismissesEditor && editorInputRef.current?.contains(e.target as Node)) return;
      // a release the window never saw would otherwise leave the last gesture
      // armed and commit its accumulated delta on some later, unrelated mouseup.
      chartDragRef.current = null;
      // a pointer gesture ends any arrow burst, so the two never interleave.
      flushNudgeRef.current();

      // a chart takes the press as a whole object: it finishes any open edit,
      // then selects, leaving the grid selection where the edit left it. the
      // commit is stated here rather than left to the blur `focusContainer`
      // triggers, so both branches finish the edit for the same visible reason.
      if (!keepRefusedDraft(dismissesEditor)) {
        e.preventDefault();
        return;
      }
      const chart = pointToChart(e.clientX, e.clientY);
      if (chart) {
        setSelectedChart({ id: chart.id, movable: !readOnly && chart.movable,
          resizable: !readOnly && chart.resizable, placeholder: chart.placeholder ?? false });
        // only a primary press starts a drag: a right-press opens a context
        // menu whose release this window never sees, and an armed drag would
        // then land on whatever the next unrelated click released over.
        if (!readOnly && chart.movable && e.button === 0) {
          chartDragRef.current = { id: chart.id, clientX: e.clientX, clientY: e.clientY };
        }
        setChartPreview(null);
        // no click start: a press on a chart is not a cell click, so it must
        // not follow a hyperlink in whatever cell sits behind it.
        clickStartRef.current = null;
        focusContainer();
        e.preventDefault();
        return;
      }

      setSelectedChart(null);
      setChartPreview(null);
      // an async reopen leaves the previous frame painted, so a chart here can
      // outlive `selection` for a moment. that is fine: the chart branch has
      // already returned above, and selecting a chart the user can still see is
      // what should happen. only the cell path needs a selection to extend.
      if (!selection) return;
      const addr = pointToCell(e.clientX, e.clientY);
      if (!addr) return;
      if (e.shiftKey) setSelection((prev) => (prev ? extendTo(prev, addr, limits()) : prev));
      else setSelection(selectionAt(mergeAnchorCell(addr, merges())));
      // no click start: a press that dismissed the editor must not also follow a
      // hyperlink in the cell it selects.
      clickStartRef.current = dismissesEditor ? null : addr;
      draggingRef.current = true;
      setDragging(true);
      focusContainer();
    },
    [editing, selection, pointToCell, pointToChart, limits, focusContainer, keepRefusedDraft, readOnly]
  );

  const onMouseMove = useCallback(
    (e: React.MouseEvent<HTMLDivElement>) => {
      const chartDrag = chartDragRef.current;
      // plugin chrome owns the pointer: no grid gesture, and no hover of what lies beneath.
      if (fromPlugin(e)) {
        if (!chartDrag) {
          e.currentTarget.style.cursor = 'default';
          e.currentTarget.title = '';
        }
        return;
      }
      // a captured resize handle owns hover feedback until it is released.
      if (chartResizeActive()) return;
      if (chartDrag) {
        // the button came back up somewhere this window never heard about, so
        // the gesture is over; do not keep accumulating it.
        if (e.buttons === 0) {
          chartDragRef.current = null;
          setChartPreview(null);
          return;
        }
        e.currentTarget.style.cursor = 'move';
        // a tooltip from whatever cell was hovered before must not ride along.
        e.currentTarget.title = '';
        setChartPreview({
          kind: 'move',
          x: e.clientX - chartDrag.clientX,
          y: e.clientY - chartDrag.clientY,
        });
        return;
      }
      const addr = pointToCell(e.clientX, e.clientY);
      if (!addr) {
        if (!draggingRef.current) {
          e.currentTarget.style.cursor = 'default';
          e.currentTarget.title = '';
        }
        return;
      }
      if (!draggingRef.current) {
        const chart = pointToChart(e.clientX, e.clientY);
        if (chart) {
          // a pinned chart still selects on click, so it must not read as a cell.
          e.currentTarget.style.cursor = !readOnly && chart.movable ? 'move' : 'pointer';
          e.currentTarget.title = '';
          return;
        }
        const hyperlink = frameRef.current
          ? hyperlinkAtCell(frameRef.current, addr.row, addr.col)
          : null;
        e.currentTarget.style.cursor = hyperlink ? 'pointer' : 'default';
        e.currentTarget.title = hyperlink?.tooltip ?? '';
        return;
      }
      setSelection((prev) => (prev ? extendTo(prev, addr, limits()) : prev));
    },
    [pointToCell, pointToChart, limits, readOnly]
  );

  const activateHyperlink = useCallback(
    (addr: CellAddr): boolean => {
      const handle = handleRef.current;
      const currentFrame = frameRef.current;
      if (!handle || !currentFrame || !sheetInfo) return false;
      const hyperlink = hyperlinkAtCell(currentFrame, addr.row, addr.col);
      if (!hyperlink) return false;
      const href = safeExternalHyperlink(hyperlink);
      if (href) {
        window.open(href, '_blank', 'noopener,noreferrer');
        return true;
      }
      if (!hyperlink.location) return true;
      const currentName = sheetInfo.sheetNames[activeSheet] ?? '';
      const destination = parseHyperlinkLocation(hyperlink.location, currentName);
      if (!destination) return true;
      const targetSheet = sheetInfo.sheetNames.findIndex(
        (name) => name.toLowerCase() === destination.sheetName.toLowerCase()
      );
      if (targetSheet < 0) return true;
      try {
        handle.setActiveSheet(targetSheet);
        setRenaming(null);
        const position = handle.cellPosition(targetSheet, destination.row, destination.col);
        setSheetInfo(handle.sheetInfo());
        requestAnimationFrame(() => {
          const scroll = scrollRef.current;
          if (!scroll) return;
          scroll.scrollLeft = position.x * zoom;
          scroll.scrollTop = position.y * zoom;
        });
        setSelection(selectionAt({ row: destination.row, col: destination.col }));
        dropDrafts();
        setCapturedFormat(null);
        paintSourceRef.current = null;
        setError(null);
      } catch (error) {
        setError(error instanceof Error ? error.message : String(error));
      }
      return true;
    },
    [activeSheet, sheetInfo, zoom, setRenaming]
  );
  const followLinkFromMirror = useCallback(
    (row: number, col: number) => {
      activateHyperlink({ row, col });
    },
    [activateHyperlink]
  );

  const onClick = useCallback(
    (e: React.MouseEvent) => {
      if (fromPlugin(e)) return;
      if (editing) {
        clickStartRef.current = null;
        return;
      }
      const addr = pointToCell(e.clientX, e.clientY);
      const start = clickStartRef.current;
      clickStartRef.current = null;
      if (!addr || !start || addr.row !== start.row || addr.col !== start.col) return;
      activateHyperlink(addr);
    },
    [activateHyperlink, editing, pointToCell]
  );

  const onDoubleClick = useCallback(
    (e: React.MouseEvent) => {
      if (editing || fromPlugin(e)) return;
      if (pointToChart(e.clientX, e.clientY)) return;
      const addr = pointToCell(e.clientX, e.clientY);
      if (
        addr &&
        frameRef.current &&
        hyperlinkAtCell(frameRef.current, addr.row, addr.col)
      ) {
        return;
      }
      if (selection) openEditor();
    },
    [editing, openEditor, pointToCell, pointToChart, selection]
  );

  const onMouseLeave = useCallback((e: React.MouseEvent<HTMLDivElement>) => {
    e.currentTarget.style.cursor = 'default';
    e.currentTarget.title = '';
  }, []);

  const grid = frame?.grid;
  const renderedSelection = selection
    ? expandRangeToMergedCells(normalizeRange(selection), visibleMergedRanges, showSheetHeaders)
    : null;
  const renderedFocus = selection
    ? expandRangeToMergedCells(
        {
          top: selection.focus.row,
          left: selection.focus.col,
          bottom: selection.focus.row,
          right: selection.focus.col,
        },
        visibleMergedRanges
      )
    : null;
  const selRect = grid && renderedSelection ? rangeRect(grid, renderedSelection) : null;
  const focusRect = grid && renderedFocus ? rangeRect(grid, renderedFocus) : null;
  const editRect = grid && editing ? cellRect(grid, editing.row, editing.col) : null;
  const scaledSelectionRect = selRect ? scaledRect(selRect, zoom) : null;
  const selectionBottomRight = grid && renderedSelection
    ? cellRect(grid, renderedSelection.bottom, renderedSelection.right)
    : null;
  const fillHandleRect = fillHandleAnchor(
    scaledSelectionRect,
    selectionBottomRight ? scaledRect(selectionBottomRight, zoom) : null
  );
  const scaledFocusRect = focusRect ? scaledRect(focusRect, zoom) : null;
  const selectionMarquee = scaledSelectionRect ? marqueeBox(scaledSelectionRect) : null;
  const focusMarquee = scaledFocusRect ? marqueeBox(scaledFocusRect, ACTIVE_CELL_WIDTH) : null;
  const selectionFills = showSheetHeaders && scaledSelectionRect
    ? marqueeFills(scaledSelectionRect, scaledFocusRect)
    : [];
  const scaledEditRect = editRect ? scaledRect(editRect, zoom) : null;
  const editColors = editRect ? cellEditorColors(frameRef.current, editRect) : null;

  // the selected chart's outline, placed from the engine-published region. A
  // resize preview is clamped in sheet space, then projected back; a move
  // preview is a plain CSS-pixel offset so the box tracks the pointer.
  // the engine clamps to the last cell's far edge, not to the used range, so
  // read that edge once per chart and frame rather than on every preview move.
  const chartSheetExtent = useMemo(() => {
    const handle = handleRef.current;
    if (!selectedChartRegion || !handle) return undefined;
    try {
      const last = handle.cellRect(activeSheet, SHEET_MAX_ROW, SHEET_MAX_COL);
      return { width: last.x + last.w, height: last.y + last.h };
    } catch {
      return undefined;
    }
  }, [selectedChartRegion, activeSheet, frame]);
  const paintedFrame = paintedRef.current;
  const chartSpace = selectedChartRegion && paintedFrame && paintedFrame.frame === frame && sheetInfo
    ? chartResizeSpace(selectedChartRegion, {
        x: paintedFrame.viewport.x, y: paintedFrame.viewport.y,
        frozenRows: sheetInfo.frozenRows, frozenCols: sheetInfo.frozenCols,
        sheetWidth: chartSheetExtent?.width, sheetHeight: chartSheetExtent?.height,
      })
    : undefined;
  const chartPreviewRect = selectedChartRegion && chartPreview?.kind === 'resize'
    ? chartResizeRect(selectedChartRegion.rect, chartPreview.handle, chartPreview.dx, chartPreview.dy, chartSpace)
    : selectedChartRegion?.rect ?? null;
  const chartOutlineRect = chartPreviewRect ? scaledRect(chartPreviewRect, zoom) : null;
  const chartMovePreview = chartPreview?.kind === 'move' ? chartPreview : null;
  const showChartHandles = Boolean(chartOutlineRect && selectedChart?.movable && selectedChart.resizable &&
    !selectedChart.placeholder && !readOnly && !chartMovePreview && !nudgeOffset);

  const spacerWidth = sheetInfo ? sheetInfo.contentWidth * zoom : undefined;
  const spacerHeight = sheetInfo ? sheetInfo.contentHeight * zoom : undefined;
  const formulaValue = formulaDraft ?? focusedCell?.input ?? '';

  // switch sheets: retarget the core, reset scroll + selection, reread info.
  const switchSheet = (index: number) => {
    const handle = handleRef.current;
    if (!handle) return;
    // the burst belongs to the sheet it was typed on.
    if (!settlePendingEditsRef.current()) {
      (editing ? editorInputRef.current : formulaInputRef.current)?.focus();
      return;
    }
    try {
      handle.setActiveSheet(index);
      resetSheetView();
      setSheetInfo(handle.sheetInfo());
      showRejected(index);
      commandController.refresh();
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    }
  };

  const finishRename = (input: HTMLInputElement, commit: boolean, returnFocus = false) => {
    const sheet = renamingRef.current;
    if (sheet === null || sheet !== activeSheetRef.current || readOnlyRef.current) return;
    setRenaming(null);
    const generation = generationRef.current;
    if (returnFocus) requestAnimationFrame(() => {
      const { activeElement, body } = input.ownerDocument;
      if (generationRef.current === generation && activeSheetRef.current === sheet &&
        (activeElement === input || activeElement === body)) {
        tabsRef.current?.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]')?.focus();
      }
    });
    if (commit) {
      void commandController.store.execute('renameSheet', { name: input.value }).then((result) => {
        if (!result.ok && generationRef.current === generation) setRefusal({ message: result.failure.message });
      });
    }
  };

  pluginEditorRef.current.navigator = {
    selectCells(handle, target, focus, live) {
      const sheet = sheetIndexOf(handle, target?.sheetId);
      const next = target?.selection;
      if (
        sheet < 0 ||
        !isCellOf(handle, sheet, next?.anchor?.row, next?.anchor?.col) ||
        !isCellOf(handle, sheet, next?.focus?.row, next?.focus?.col)
      ) {
        return 'missing-target';
      }
      showSheet(handle, sheet, next);
      revealCell(sheet, next.focus.row, next.focus.col, 'nearest', live);
      if (focus) focusContainer();
      return null;
    },
    scrollToCell(handle, target, align, live) {
      const sheet = sheetIndexOf(handle, target?.sheetId);
      if (sheet < 0 || !isCellOf(handle, sheet, target.row, target.col)) return 'missing-target';
      if (sheet !== activeSheetRef.current) showSheet(handle, sheet, null);
      revealCell(sheet, target.row, target.col, align, live);
      return null;
    },
  };

  const requestSave = useSaveRequest({
    document: () => handleRef.current,
    onSaveRequest,
    fail(value) {
      const cause = value instanceof Error ? value : new Error(String(value));
      if (isEngineTrap(value)) {
        setError(cause.message);
        return commandReason('command-failed', { translate: t }).message;
      }
      try {
        if (asyncHostRef && !error && !renderError) onErrorRef.current?.(cause, { recoverable: true });
        else onErrorRef.current?.(cause);
      } catch {}
      const message = t('editor.failedToSave' as string as TranslationKey);
      setRefusal({ code: 'command-failed', message });
      return message;
    },
  });
  const bridge: XlsxEditorBridge = {
    requestSave,
    handle: () => handleRef.current,
    status: () => (handleRef.current ? 'ready' : file && !error ? 'loading' : 'empty'),
    readOnly: () => readOnlyRef.current,
    allowHostProposals: () => allowHostProposalsRef.current,
    collaborative: () => collaborationEnabled,
    mutation: () => mutationRef.current,
    generation: () => generationRef.current,
    view: () => ({
      sheet: activeSheetRef.current,
      selection: selectionRef.current,
      chartSelected: selectedChartRef.current !== null,
      zoom: zoomRef.current,
      capturedFormat: capturedFormatRef.current,
      borderStyle: borderStyleChoiceRef.current,
      borderColor: borderColorChoiceRef.current,
      proposals: proposalsRef.current,
      proposalsAvailable,
      proposalsPanelOpen: proposalsPanelOpenRef.current,
      pngExport: pngExportAvailable,
    }),
    coordinator,
    i18n: () => i18n,
    translate: t,
    fontFamilies,
    apply: applyResult,
    beginSheetRename: () => setRenaming(activeSheetRef.current),
    fail: (cause) => setError(cause instanceof Error ? cause.message : String(cause)),
    refuse: (code, message) => setRefusal({ code, message }),
    setZoom,
    setProposalsPanelOpen,
    setReplaceOpen: (open) => { if (open) openReplaceDialog(); else setReplaceOpen(false); },
    setCapturedFormat: (format, source) => {
      setCapturedFormat(format);
      paintSourceRef.current = source;
    },
    setBorderStyle: (style) => {
      borderStyleChoiceRef.current = style;
    },
    setBorderColor: (color) => {
      borderColorChoiceRef.current = color;
    },
    markStale: (proposalId, cells) =>
      setStaleFor(({ [proposalId]: _dropped, ...rest }) =>
        cells ? { ...rest, [proposalId]: cells } : rest
      ),
    refreshProposals,
    deliver: deliverSave,
    exportPng,
    afterPaint,
    focusGrid: focusContainer,
  };
  useXlsxCommandBinding(commandController, bridge, rowsForSelection);
  useCommandShortcuts(commandController, rootRef, { shortcuts, onShortcutIssue });

  const startComposition = (source: InputDraft['source']) => {
    let settle: (ended: boolean) => void = () => {};
    const done = new Promise<boolean>((resolve) => {
      settle = (ended) => setTimeout(() => resolve(ended), 0);
    });
    compositionRef.current = { source, done, settle };
  };
  const endComposition = () => {
    compositionRef.current?.settle(true);
    compositionRef.current = null;
  };
  // a composition whose input goes away never ends; commands waiting on it fail.
  const abandonComposition = useCallback((source: InputDraft['source']) => {
    const composition = compositionRef.current;
    if (composition?.source !== source) return;
    composition.settle(false);
    compositionRef.current = null;
  }, []);
  const attachCellInput = useCallback(
    (element: HTMLInputElement | null) => {
      editorInputRef.current = element;
      if (!element) abandonComposition('cell');
    },
    [abandonComposition]
  );
  const attachFormulaInput = useCallback(
    (element: HTMLInputElement | null) => {
      formulaInputRef.current = element;
      if (!element) abandonComposition('formula');
    },
    [abandonComposition]
  );

  const formulaGated = (focus: CellAddr) => {
    const target = mergeAnchorCell(focus, merges());
    return !cellEditable(target.row, target.col);
  };
  const formulaWritable = !readOnly && selection !== null && selectedChart === null &&
    !(editGate.gatesEdits() && formulaGated(selection.focus));
  const formulaBar: FormulaBarBinding = {
    onNavigate: (cell) => { selectCells(activeSheetRef.current, selectionAt(cell)); focusContainer(); },
    a1: focusedCell?.a1 ?? '',
    value: formulaValue,
    disabled: !sheetInfo || !selection,
    readOnly: !formulaWritable,
    inputRef: attachFormulaInput,
    onChange: (value) => {
      const current = selectionRef.current;
      if (!formulaWritable || readOnlyRef.current || !current || selectedChartRef.current) return;
      setFormulaDraft(value);
      const target = mergeAnchorCell(current.focus, merges());
      coordinator.setDraft(draftFor('formula', target.row, target.col, value));
    },
    onCommit: (move) => {
      if (commitFormula(move)) focusContainer();
    },
    onCancel: () => {
      const draft = coordinator.draft;
      if (draft?.source === 'formula') {
        coordinator.discard(draft);
        coordinator.setDraft(null);
      }
      setFormulaDraft(null);
      focusContainer();
      showRejected(activeSheet);
    },
    onBlur: () => {
      if (!suppressFormulaBlurRef.current) commitFormula();
    },
    onCompositionStart: () => startComposition('formula'),
    onCompositionEnd: endComposition,
  };

  const defaultToolbar = (
    <EditorToolbar mode="commands">
      <EditorToolbar.Toolbar />
      <div style={xlsxToolbarStyles.rail} role="group" aria-label={t('toolbar.formulaBarLabel')}>
        <EditorToolbar.FormulaBar />
        <div style={toolbarSeparatorStyle} aria-hidden="true" />
        <PresenceStrip
          peers={awarenessPeers}
          sheetIds={sheetInfo?.sheetIds ?? []}
          sheetNames={sheetInfo?.sheetNames ?? []}
          activeSheet={activeSheet}
        />
        {proposalsAvailable && (
          <div style={xlsxToolbarStyles.proposals}>
            <ProposalsButton />
          </div>
        )}
      </div>
    </EditorToolbar>
  );
  const toolbarContent = !showToolbar
    ? null
    : toolbar === undefined
      ? readOnly
        ? allowHostProposals && proposalsAvailable ? <ProposalsButton /> : null
        : defaultToolbar
      : toolbar;

  const renderDock = (placement: DockPlacement) =>
    pluginHost.managed ? (
      <PluginDock
        host={pluginHost.host}
        placement={placement}
        activations={pluginHost.activations.filter(
          (activation) => activation.plugin.panel?.placement === placement
        )}
        available={dockArea}
      />
    ) : null;

  const editor = (
    <div
      dir="ltr"
      ref={rootRef}
      className={className}
      role="application"
      aria-label={t('editor.appLabel')}
      onKeyDownCapture={(event) => { if (!fromPlugin(event) && event.key === 'Escape') cellClipboard.escape(); }}
      style={{
        position: 'relative',
        display: 'flex',
        flexDirection: 'column',
        width: '100%',
        height: '100%',
        minWidth: 0,
        color: '#202124',
        background: '#ffffff',
        fontFamily: 'ui-sans-serif, system-ui, sans-serif',
        ...style,
      }}
    >
      {toolbarContent != null && (
        <div
          data-testid="xlsx-toolbar"
          style={toolbar === undefined ? xlsxToolbarStyles.shell : xlsxToolbarStyles.host}
        >
          {toolbarContent}
        </div>
      )}
      {asyncHostRef && collaborationProvider && <ConnectionEnded provider={collaborationProvider}
        readOnly={readOnly} t={t} reloadPage={t('editor.reloadPage')} />}
      <div ref={dockAreaRef} data-testid="xlsx-workspace" style={workspaceStyles.workspace}>
        {renderDock('left')}
        <div style={workspaceStyles.center}>
          <ReplaceDialog
            open={replaceOpen}
            target={replaceTarget}
            api={replaceApi}
            readOnly={readOnly}
            onClose={() => setReplaceOpen(false)}
            onApplied={applyReplaceResult}
          />
          {proposalsAvailable && proposalsPanelOpen && (
            <ProposalsPanel
              proposals={proposals}
              staleFor={staleFor}
              style={{
                top: 4,
                right: 8,
                width: 'min(320px, calc(100% - 16px))',
                maxHeight: 'min(420px, calc(100% - 12px))',
              }}
            />
          )}
          {pluginHost.rowGutter && (
            <PluginRowGutter
              host={pluginHost.host}
              index={pluginHost.rowGutter}
              painted={pluginHost.painted}
              zoom={zoom}
              top={showSheetHeaders ? COLUMN_HEADER_HEIGHT : 0}
            />
          )}

          <SheetGrid frame={frame} zoom={zoom} leadingInset={pluginHost.rowGutter ? ROW_GUTTER_WIDTH * zoom : 0}
            showSheetHeaders={showSheetHeaders}
            headerHandlers={headerHandlers} selection={selection} sheet={activeSheet}
            selectAllLabel={t('commands.selectAll')}>
          <div
            ref={scrollRef}
            data-testid="xlsx-scroll"
            tabIndex={0}
            onKeyDown={onKeyDown}
            onMouseDown={onMouseDown}
            onMouseMove={onMouseMove}
            onMouseLeave={onMouseLeave}
            onClick={onClick}
            onDoubleClick={onDoubleClick}
            style={{
              position: 'relative',
              flex: 1,
              overflow: 'auto',
              minHeight: 0,
              outline: 'none',
              ...(pluginHost.rowGutter && !showSheetHeaders ? { marginLeft: ROW_GUTTER_WIDTH * zoom } : {}),
            }}
          >
            <div
              style={{
                position: 'absolute',
                top: 0,
                left: 0,
                width: spacerWidth ?? '100%',
                height: spacerHeight ?? '100%',
              }}
            />
            {/* one sticky layer pins the canvas and overlays to the viewport top-left
                so overlay children share the canvas's coordinate space, a separate
                sticky sibling would sit below the full-height canvas in flow and
                scroll-jump when a child (the in-cell editor) is focused. */}
            <div style={{ position: 'sticky', top: 0, left: 0, width: 0, height: 0 }}>
              <canvas
                ref={canvasRef}
                style={{ display: 'block', position: 'absolute', top: 0, left: 0 }}
              />
              {pluginHost.managed && (
                <PluginOverlays
                  host={pluginHost.host}
                  activations={pluginHost.activations}
                  layerRef={pluginHost.overlayLayerRef}
                  width={(frame?.width ?? 0) * zoom}
                  height={(frame?.height ?? 0) * zoom}
                />
              )}

              <div
                data-testid="xlsx-overlay-host"
                style={{
                  position: 'absolute',
                  top: 0,
                  left: 0,
                  width: 0,
                  height: 0,
                  pointerEvents: 'none',
                }}
              >
                {/* with headers, the marquee's edges snap to the same pixel grid
                    as the header bands: the range ring is one pixel inside each
                    boundary, the active-cell ring two pixels across it, and the
                    wash stops at the active cell. */}
                {scaledSelectionRect && selectionMarquee && !selectedChart && (
                  <>
                    {selectionFills.map((fill, index) => (
                      <div
                        key={index}
                        data-testid="xlsx-selection-fill"
                        style={{
                          position: 'absolute',
                          left: fill.x,
                          top: fill.y,
                          width: fill.w,
                          height: fill.h,
                          background: SELECTION_FILL,
                          pointerEvents: 'none',
                        }}
                      />
                    ))}
                    <div
                      data-testid="xlsx-selection"
                      style={showSheetHeaders ? {
                        position: 'absolute',
                        left: selectionMarquee.left,
                        top: selectionMarquee.top,
                        width: selectionMarquee.width,
                        height: selectionMarquee.height,
                        boxShadow: `inset 0 0 0 ${MARQUEE_WIDTH}px ${MARQUEE_COLOR}`,
                        pointerEvents: 'none',
                      } : {
                        position: 'absolute',
                        left: scaledSelectionRect.x,
                        top: scaledSelectionRect.y,
                        width: scaledSelectionRect.w,
                        height: scaledSelectionRect.h,
                        boxSizing: 'border-box',
                        border: `1px solid ${BRAND}`,
                        background: 'rgba(33, 115, 70, 0.12)',
                      }}
                    />
                  </>
                )}
                {fillHandle && !readOnly && !editing && !coordinator.draft && !selectedChart &&
                  fillHandleRect && renderedSelection && !coversWholeTrack(renderedSelection, limits()) && (
                  <FillHandle
                    rect={fillHandleRect}
                    source={renderedSelection}
                    rectForRange={fillPreviewRect}
                    cellAt={pointToCell}
                    onFill={fillSelection}
                    ariaLabel={t('a11y.fillHandleLabel')}
                  />
                )}
                {chartOutlineRect && (
                  <div
                    data-testid="xlsx-chart-selection"
                    data-chart-id={selectedChart?.id}
                    aria-hidden
                    style={{
                      position: 'absolute',
                      left:
                        chartOutlineRect.x +
                        (chartMovePreview?.x ?? 0) +
                        (nudgeOffset?.x ?? 0) * zoom,
                      top:
                        chartOutlineRect.y +
                        (chartMovePreview?.y ?? 0) +
                        (nudgeOffset?.y ?? 0) * zoom,
                      width: chartOutlineRect.w,
                      height: chartOutlineRect.h,
                      boxSizing: 'border-box',
                      border: `2px solid ${BRAND}`,
                      boxShadow: '0 1px 6px rgba(0, 0, 0, 0.25)',
                      background: chartMovePreview ? 'rgba(33, 115, 70, 0.08)' : 'transparent',
                    }}
                  />
                )}
                {chartOutlineRect && showChartHandles && (
                  <ChartResizeHandles rect={chartOutlineRect}
                    onStart={(handle, event) => {
                      flushNudgeRef.current();
                      startChartResize(handle, event);
                    }}
                    onNudge={nudgeChartResize} />
                )}
                {scaledFocusRect && focusMarquee && !selectedChart && !editing && (
                  <div
                    data-testid={showSheetHeaders ? 'xlsx-active-cell' : undefined}
                    style={showSheetHeaders ? {
                      position: 'absolute',
                      left: focusMarquee.left,
                      top: focusMarquee.top,
                      width: focusMarquee.width,
                      height: focusMarquee.height,
                      boxShadow: `inset 0 0 0 ${ACTIVE_CELL_WIDTH}px ${MARQUEE_COLOR}`,
                      pointerEvents: 'none',
                    } : {
                      position: 'absolute',
                      left: scaledFocusRect.x,
                      top: scaledFocusRect.y,
                      width: scaledFocusRect.w,
                      height: scaledFocusRect.h,
                      boxSizing: 'border-box',
                      border: `2px solid ${BRAND}`,
                    }}
                  />
                )}
                <RemoteSelections
                  peers={awarenessPeers}
                  grid={grid}
                  sheetIds={sheetInfo?.sheetIds ?? []}
                  activeSheet={activeSheet}
                  zoom={zoom}
                  mergedRanges={visibleMergedRanges}
                />
                {!readOnly && editing && scaledEditRect && (
                  <input
                    ref={attachCellInput}
                    data-testid="xlsx-cell-editor"
                    dir={readsRightToLeft(editing.value, paintedText(frameRef.current, editRect)) ? 'rtl' : 'ltr'}
                    value={editing.value}
                    onChange={(e) => {
                      const value = e.target.value;
                      setEditing((prev) => (prev ? { ...prev, value } : prev));
                      if (editing) {
                        coordinator.setDraft(draftFor('cell', editing.row, editing.col, value));
                      }
                    }}
                    onCompositionStart={() => startComposition('cell')}
                    onCompositionEnd={endComposition}
                    onKeyDown={(e) => {
                      if (!commandController.claimsKey(e)) e.stopPropagation();
                      if (e.nativeEvent.isComposing || e.keyCode === 229) return;
                      if (e.key === 'Enter') {
                        commitEditor(e.shiftKey ? 'up' : 'down');
                        e.preventDefault();
                      } else if (e.key === 'Tab') {
                        commitEditor(e.shiftKey ? 'left' : 'right');
                        e.preventDefault();
                      } else if (e.key === 'Escape') {
                        cancelEditor();
                        e.preventDefault();
                      }
                    }}
                    onBlur={(event) => {
                      if (suppressBlurRef.current) {
                        suppressBlurRef.current = false;
                        return;
                      }
                      commitEditor(undefined, event.relatedTarget);
                    }}
                    style={{
                      position: 'absolute',
                      left: scaledEditRect.x,
                      top: scaledEditRect.y,
                      width: scaledEditRect.w,
                      height: scaledEditRect.h,
                      boxSizing: 'border-box',
                      border: `2px solid ${BRAND}`,
                      padding: '0 3px',
                      font: `${13 * zoom}px system-ui, sans-serif`,
                      background: editColors?.background,
                      color: editColors?.color,
                      pointerEvents: 'auto',
                      outline: 'none',
                    }}
                  />
                )}
              </div>
            </div>
          </div>
          </SheetGrid>
          {renderDock('bottom')}
        </div>
        {renderDock('right')}
        {file && !handleRef.current && !error ? (
          <LoadingLayer>{loadingIndicator}</LoadingLayer>
        ) : null}
      </div>

      {a11yGrid && (
        <>
          <A11yGridTable grid={a11yGrid} style={visuallyHidden} onFollowLink={followLinkFromMirror} />
          {a11yGrid.charts.map((chart, index) => (
            <div key={`${index}:${chart.label}`} style={visuallyHidden} role="img" aria-label={chart.label} />
          ))}
        </>
      )}

      {renderError && (
        <div
          data-testid="xlsx-render-error"
          role="alert"
          style={{
            position: 'absolute',
            inset: 0,
            display: 'grid',
            placeItems: 'center',
            padding: 16,
            textAlign: 'center',
            color: '#b00020',
            background: '#ffffff',
          }}
        >
          {renderError}
        </div>
      )}

      {error && <WorkbookFailure kind={joinRefused ? 'join' : 'open'} details={error} />}
      {refusal && (
        <div data-testid="xlsx-input-refusal" role="alert">
          {refusal.message ?? (refusal.code && commandReason(refusal.code, { translate: t }).message)}
        </div>
      )}

      {sheetInfo && sheetInfo.sheetNames.length > 0 && (
        <div
          ref={tabsRef}
          data-testid="xlsx-sheet-tabs"
          role="tablist"
          aria-label={t('editor.sheetTabsLabel')}
          style={{
            display: 'flex',
            gap: 2,
            padding: '4px 6px',
            borderTop: '1px solid #e0e0e0',
            background: '#fafafa',
            overflowX: 'auto',
          }}
        >
          {sheetInfo.sheetNames.map((name, i) => {
            const active = i === sheetInfo.activeSheet;
            return !readOnly && renaming === i && active ? (
              <input key={i} data-testid="xlsx-sheet-rename" aria-label={t('editor.renameSheetLabel')}
                defaultValue={name} maxLength={31} autoFocus onFocus={(event) => event.currentTarget.select()}
                onKeyDown={(event) => {
                  if (event.key === 'Enter' || event.key === 'Escape') {
                    event.preventDefault();
                    event.stopPropagation();
                    finishRename(event.currentTarget, event.key === 'Enter', true);
                  }
                }}
                onBlur={(event) => finishRename(event.currentTarget, true)}
                style={{ border: `1px solid ${BRAND}`, padding: '3px 8px', font: 'inherit', width: Math.max(80, name.length * 9) }}
              />
            ) : (
              <button
                key={i}
                role="tab"
                aria-selected={active}
                onClick={() => switchSheet(i)}
                onDoubleClick={() => {
                  if (commandController.store.getState('renameSheet').enabled) void commandController.store.execute('renameSheet', null);
                }}
                style={{
                  border: 'none',
                  padding: '4px 12px',
                  cursor: 'pointer',
                  borderBottom: active ? `2px solid ${BRAND}` : '2px solid transparent',
                  fontWeight: active ? 600 : 400,
                  background: active ? '#ffffff' : 'transparent',
                }}
              >
                {name}
              </button>
            );
          })}
        </div>
      )}
      {headerMenu.element}
    </div>
  );

  return (
    <XlsxCommandContext.Provider value={commandController.store}>
      <EditorChromeContext.Provider value={true}>
        <FormulaBarContext.Provider value={formulaBar}>{editor}</FormulaBarContext.Provider>
      </EditorChromeContext.Provider>
    </XlsxCommandContext.Provider>
  );
}

/** The proposals-panel toggle, with the number of pending proposals. */
function ProposalsButton() {
  const command = useXlsxCommand('proposalsPanel');
  const count = command.state.value ?? 0;
  return (
    <ToolbarButtonBase
      testId="xlsx-proposals-button"
      onClick={() => void command.execute()}
      disabled={!command.state.enabled}
      description={command.state.enabled ? undefined : command.state.disabledReason.message}
      active={command.state.active === true}
      toggle
      ariaExpanded={command.state.active === true}
      title={command.label}
      value={count}
      style={{ width: count > 0 ? 42 : 28 }}
    >
      <ToolbarIcon name="proposals" size={18} />
      {count > 0 && (
        <span data-testid="xlsx-proposals-count" style={xlsxToolbarStyles.count}>
          {count}
        </span>
      )}
    </ToolbarButtonBase>
  );
}

