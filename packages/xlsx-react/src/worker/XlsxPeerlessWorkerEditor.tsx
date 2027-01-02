import { useInputConventions } from '../formatLocale';
import { XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from '../sheetLimits';
import { ConnectionEnded } from '@betteroffice/shared/ConnectionEnded';
import { usePluginGestures } from '@betteroffice/shared/plugin-host/usePluginGestures';
import { useAutosave } from '@betteroffice/shared/autosave/useAutosave';
import type { NavigationContext } from '../selectionData';
import {
  clearedCells, copiedSelection, createSelectionDataNavigation, MAX_CLEAR_CELLS, mergeAnchorCell, reachesSheetEdge,
  sameSelection, selectedBlock, selectionDataRequest, selectionFrameContains, selectionHidden, selectionMerges,
} from '../selectionData';
import {
  cellAtPoint, cellRect, extendTo, hyperlinkAtCell, isProposalsAvailable,
  normalizeRange, paintDisplayList, parseHyperlinkLocation, safeExternalHyperlink, selectionAt,
  selectionKeyReducer, toTsv,
} from '@betteroffice/xlsx';
import type {
  CellAddr, CellInputEdit, CellRange, ChartResizeEdges, Proposal, Selection, Viewport, WorkbookSheetView,
  WorkbookSheetSummary, XlsxCellAddress, XlsxEditResult, XlsxRangeTarget, XlsxValidationResult,
} from '@betteroffice/xlsx';
import type { WorkbookCommandSelection } from '@betteroffice/xlsx/worker';
import { editorExportFaces, useDefaultFonts } from '../useDefaultFonts';
import { memo, useCallback, useEffect, useId, useInsertionEffect, useLayoutEffect, useMemo, useReducer, useRef, useState } from 'react';
import type { KeyboardEvent, MouseEvent, SetStateAction, SyntheticEvent } from 'react';
import { flushSync } from 'react-dom';
import { createXlsxCommandController, XlsxCommandAdmissionError, XlsxHostRefusalError } from '../commands/createXlsxCommandStore';
import { isMacPlatform, matchesChord } from '../commands/descriptors';
import { useContextMenu } from '@betteroffice/shared/react-toolbar/ContextMenu';
import type { OverflowMenuEntry } from '@betteroffice/shared/react-toolbar/MenuList';
import { xlsxContextMenuEntries, type XlsxContextFreezeTarget } from '../contextMenu/menus';
import { commandReason, initialZoomScale } from '../commands/evaluate';
import { REFUSAL_CAUSE_KEYS, type XlsxRefusalCause } from '../commands/refusalCause';
import type { XlsxCommandFailureCode } from '../commands/types';
import type { InputDraft, InputSeal } from '../commands/inputCoordinator';
import { inPluginChrome, pluginEventStore } from '../commands/pluginEvents';
import { isTextField, leavesEditor, useCommandShortcuts } from '../commands/useCommandShortcuts';
import { useSaveRequest } from '../commands/useSaveRequest';
import { useSlowSave } from '../commands/useSlowSave';
import { deniedClipboard, usePeerlessWorkerXlsxCommands } from '../commands/usePeerlessWorkerXlsxCommands';
import { WorkerInputRefusal } from '../commands/workerInputErrors';
import { asError } from './asError';
import { readWorkerCellInput } from './WorkerCellInputReader';
import {
  createPeerlessWorkerInputCoordinator, PeerlessWorkerCommandRefusal, type PeerlessWorkerCommandInput,
  type PeerlessWorkerCommandTicket, type PeerlessWorkerInputEvent,
} from '../commands/peerlessWorkerInputCoordinator';
import { XlsxCommandContext } from '../commands/XlsxCommandProvider';
import { EditorToolbar } from '../components/EditorToolbar';
import { EditorChromeContext, PeerlessChromeContext } from '../components/EditorToolbarContext';
import type { BorderStyle } from '../components/Toolbar';

import { ToolbarCommandButton } from '../components/toolbar/ToolbarCommand';
import type { TranslationKey } from '@betteroffice/xlsx-i18n';
import { useTranslation } from '../i18n';
import type { XlsxRevealAlignment } from '../plugins/createPluginClients';
import { createPeerlessPluginClients } from '../plugins/createPeerlessPluginClients';
import { createPeerlessPluginDocument, createPeerlessPluginGeometry } from '../plugins/createPeerlessPluginDocument';
import type { XlsxPluginDocumentAccess } from '../plugins/createPluginDocumentAccess';
import {
  changedEdits, coverRanges, formatsGate, formulaMoves, GATE_CELL_LIMIT, gatedPaste, inputRanges, writtenInputs,
} from '../plugins/editGate';
import type { XlsxPluginCellCommit, XlsxPluginCellRef, XlsxPluginNavigationFailureCode } from '../plugins/types';
import { PluginOverlays } from '../plugins/PluginOverlays';
import { PluginRowGutter } from '../plugins/PluginRowGutter';
import { ROW_GUTTER_WIDTH } from '../plugins/rowDecorations';
import { PluginDock, useDockArea, type DockPlacement } from '../plugins/PluginPanels';
import { useXlsxPluginHost, type XlsxPluginHostBinding } from '../plugins/useXlsxPluginHost';
import { ProposalsPanel } from '../proposals/ProposalsPanel';
import {
  ReplaceDialog, type ReplaceDialogApi, type ReplaceDialogTarget, withSheetCatalog,
} from '../components/ReplaceDialog';
import { cellInViewport, deriveLimits, extendScrollExtent, nearestCellScroll, positionAtPoint } from '../viewer/sessionGeometry';
import type { WorkerEditorApiBridge } from './createWorkerEditorApi';
import type { XlsxAsyncExportBridge } from './createAsyncEditorApi';
import { PeerlessWorkbookSession, type PeerlessSessionWorkbookProps } from './usePeerlessSessionWorkbook';
import { usePeerlessSessionWorkbook } from './usePeerlessSessionWorkbook';
import {
  PeerlessWorkerPaintSource, sameViewport, type WorkerFramePaint, type WorkerPaintRequest, type WorkerPaintResult,
} from './PeerlessWorkerPaintSource';

import {
  CellClipboard, clipboardHtml, copyRangeStep, holdsPicture, newClipboardMarker, parseCellClipboardText, pastedBlock, readCellClipboard,
  readCellPaste, type CellPaste,
} from '../clipboard';
import { WorkerCellEcho } from './WorkerCellEcho';
import { WorkerDraftController, type WorkerNativeDraft } from './WorkerDraftController';
import { PeerlessWorkerInputs } from './PeerlessWorkerInputs';
import { COLUMN_HEADER_HEIGHT, columnWidthFromPx, rowHeightFromPx } from '../components/SheetGrid';
import type { SheetGridHeaderHandlers } from '../components/SheetGrid';
import { WorkerPresentationStore } from './WorkerPresentationStore';
import { useChartResizeGesture } from './useChartResizeGesture';
import { keepRatio, type ChartDragPreview, type SelectedChart } from './chartResize';
import { objectAtPoint, selectedRegion, sheetAround } from './sheetObjects';
import { pastedPicture, readSheetPicture, SHEET_PICTURE_ACCEPT, SheetPictureRefusal, type SheetPicture } from './sheetPicture';
import {
  PeerlessSelectionEffect, PeerlessSheetGrid, PeerlessWorkerAccessibility, PeerlessWorkerExtent,
  PeerlessWorkerOverlay, PeerlessWorkerPresence,
} from './PeerlessWorkerSurface';
import { PeerlessWorkerAnnouncer } from './PeerlessWorkerAnnouncer';
import { sheetPictures } from './sheetPictures';
import { mirrorSessionPaint, xlsxSessionPaintPixels } from './sessionPaint';
import { isEngineLoadError } from '@betteroffice/shared/office-session/engineLoad';
import { isSharedStateRefusal } from '@betteroffice/shared/office-session/sharedState';
import { pastesMergedCell } from '@betteroffice/shared/office-session/xlsxClipboard';
import { xlsxSessionPaintOf } from '@betteroffice/shared/office-session/xlsxSessionPaint';
import { useDocumentLayoutEffect } from '@betteroffice/shared/documentEffect';
import { WorkbookFailure } from '../components/WorkbookFailure';
import { LoadingLayer } from '../components/LoadingLayer';

const reloadPage = () => globalThis.location?.reload();
const BRAND = '#217346';
const XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function downloadWorkbook(bytes: Uint8Array, name: string) {
  const anchor = document.createElement('a');
  const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: XLSX_MIME }));
  try {
    anchor.href = url;
    anchor.download = name;
    document.body.appendChild(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    URL.revokeObjectURL(url);
  }
}

function StoppedWorkbook({ run, details, fileName }: {
  run: PeerlessWorkbookSession | null; details: string; fileName?: string;
}) {
  const { t } = useTranslation();
  const [busy, setBusy] = useState(false);
  const [failed, setFailed] = useState(false);
  const [refusedInput, setRefusedInput] = useState(false);
  const incomplete = refusedInput || run?.unsentInputIncomplete;
  const action = run ? {
    description: failed ? t('editor.recoveryFailed')
      : t('editor.recoveryDescription') + (incomplete ? ` ${t('editor.recoveryIncomplete')}` : ''),
    label: t('editor.downloadRecovery'),
    disabled: busy,
    async onClick() {
      setBusy(true);
      try {
        const rescued = await run.rescue();
        downloadWorkbook(rescued.bytes, fileName ?? 'workbook-recovery.xlsx');
        setRefusedInput(rescued.incomplete);
        setFailed(false);
      } catch {
        setFailed(true);
      } finally { setBusy(false); }
    },
  } : undefined;
  return <WorkbookFailure kind="stopped" details={details} action={action} style={{
    position: 'relative', flex: '0 0 auto', padding: '10px 16px', borderTop: '1px solid #e0e0e0', background: '#fafafa',
  }} />;
}

const chartKeys: Record<string, [number, number] | undefined> = {
  ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1],
};
const SHEET_MAX_ROW = 1_048_575;
const SHEET_MAX_COL = 16_383;

/** A sheet's scroll offset, with the extent restoring it may grow the sheet to. */
type SheetScroll = { x: number; y: number; width?: number; height?: number };

/** The far edge of a sheet, from the geometry of its last cell. */
function sheetEdge({ rect }: { rect: { x: number; y: number; w: number; h: number } }) {
  return { width: rect.x + rect.w, height: rect.y + rect.h };
}

const pictureView = (id: string, viewport: Viewport) => `${id} ${JSON.stringify(viewport)}`;

function address(cell: CellAddr): string {
  let column = '';
  for (let col = cell.col + 1; col > 0; col = Math.floor((col - 1) / 26)) {
    column = String.fromCharCode(65 + (col - 1) % 26) + column;
  }
  return `${column}${cell.row + 1}`;
}

function commandSelection(target: WorkbookCommandSelection, previous?: Selection | null): Selection | null {
  let start: CellAddr;
  let end: CellAddr;
  if (target.range.kind === 'rowCol') ({ start, end } = target.range);
  else {
    const match = /^\$?([A-Z]+)\$?([1-9]\d*)(?::\$?([A-Z]+)\$?([1-9]\d*))?$/i.exec(target.range.a1);
    if (!match) return null;
    const cell = (letters: string, row: string): CellAddr => ({ row: Number(row) - 1,
      col: [...letters.toUpperCase()].reduce((col, letter) => col * 26 + letter.charCodeAt(0) - 64, 0) - 1 });
    start = cell(match[1], match[2]);
    end = cell(match[3] ?? match[1], match[4] ?? match[2]);
  }
  const anchor = target.activeCell ?? start;
  const range = previous ? normalizeRange(previous) : null;
  if (previous && previous.anchor.row === anchor.row && previous.anchor.col === anchor.col &&
    range?.top === start.row && range.left === start.col &&
    range.bottom === end.row && range.right === end.col) return previous;
  if ((anchor.row !== start.row && anchor.row !== end.row) ||
    (anchor.col !== start.col && anchor.col !== end.col)) {
    return { ...selectionAt(anchor), range: { top: start.row, left: start.col, bottom: end.row, right: end.col } };
  }
  return { anchor: { ...anchor }, focus: {
    row: anchor.row === start.row ? end.row : start.row,
    col: anchor.col === start.col ? end.col : start.col,
  } };
}

const MAX_CLEAR_SCAN_CELLS = 10 * MAX_CLEAR_CELLS;
type RowRuns = NonNullable<Parameters<typeof clearedCells>[2]>;

function collectContent(
  edits: CellInputEdit[], cells: readonly (readonly { input: string }[])[], top: number, left: number, runs?: RowRuns,
) {
  let index = 0;
  cells.forEach((row, dr) => {
    const at = top + dr;
    if (runs) {
      while (index < runs.length && runs[index]!.end < at) index++;
      if (index === runs.length || runs[index]!.start > at) return;
    }
    row.forEach((cell, dc) => {
      if (cell.input !== '') edits.push({ row: at, col: left + dc, input: '' });
    });
  });
}

function rangeA1(range: CellRange): string {
  return `${address({ row: range.top, col: range.left })}:${address({ row: range.bottom, col: range.right })}`;
}

function handledRejection(error: unknown): Promise<never> {
  const rejected = Promise.reject(error);
  rejected.catch(() => {});
  return rejected;
}

function fromPlugin(event: SyntheticEvent): boolean {
  return pluginEventStore(event.nativeEvent) !== null || inPluginChrome(event.target);
}

function useSyncedState<T>(initial: T) {
  const [value, setValue] = useState(initial);
  const ref = useRef(value);
  const set = useCallback((next: SetStateAction<T>) => {
    ref.current = typeof next === 'function' ? (next as (previous: T) => T)(ref.current) : next;
    setValue(ref.current);
  }, []);
  return [value, set, ref] as const;
}

function samePaintRequest(painted: WorkerPaintResult, request: WorkerPaintRequest): boolean {
  const previous = painted.request;
  return previous.generation === request.generation && previous.sheet === request.sheet &&
    previous.navigation === request.navigation && previous.zoom === request.zoom &&
    previous.dpr === request.dpr && previous.width === request.width && previous.height === request.height &&
    sameViewport(previous.viewport, request.viewport);
}

const NEIGHBOR_FRAME_DELAY_MS = 400;
const NEIGHBOR_FRAME_EDIT_DELAY_MS = 1500;
const NEIGHBOR_FRAME_BUDGET_MS = 24;

interface NeighborFrame {
  sheetId: string;
  proposals: string;
  request: WorkerPaintRequest;
  paint: WorkerFramePaint;
}

function sameFrameRequest(left: WorkerPaintRequest, right: WorkerPaintRequest): boolean {
  return left.generation === right.generation && left.sheet === right.sheet && left.zoom === right.zoom &&
    left.dpr === right.dpr && left.width === right.width && left.height === right.height &&
    sameViewport(left.viewport, right.viewport);
}

function revealAxis(position: number, size: number, frozen: boolean, band: number, scroll: number, body: number,
  align: XlsxRevealAlignment): number | null {
  if (frozen) return null;
  const start = position - band;
  if (align === 'start') return Math.max(0, start);
  if (align === 'center') return Math.max(0, start - Math.max(0, body - size) / 2);
  if (start >= scroll && start + size <= scroll + body) return null;
  return start < scroll || size >= body ? start : Math.max(0, start + size - body);
}

const PeerlessDefaultToolbar = memo(function PeerlessDefaultToolbar() {
  return <EditorToolbar mode="commands"><EditorToolbar.Toolbar />
    <div style={{ display: 'flex', padding: '4px 8px' }}>
      <EditorToolbar.FormulaBar />
      {isProposalsAvailable() && <ToolbarCommandButton id="proposalsPanel" />}
    </div>
  </EditorToolbar>;
});

function guardEntries(entries: readonly OverflowMenuEntry[], ready: () => boolean): OverflowMenuEntry[] {
  const live = ready();
  return entries.map((entry) => entry.kind === 'item'
    ? { ...entry, disabled: entry.disabled || !live, onSelect: () => { if (ready()) entry.onSelect(); } }
    : entry.kind === 'submenu' ? { ...entry, disabled: entry.disabled || !live, entries: guardEntries(entry.entries, ready) }
      : entry.kind === 'group' ? { ...entry, entries: guardEntries(entry.entries, ready) } : entry);
}

/** The sheets that get a tab and Ctrl+PageUp/PageDown: hidden ones stay out, except the active one. */
function shownSheets(sheets: WorkbookSheetSummary[], active: number): WorkbookSheetSummary[] {
  return sheets.filter((sheet) => !sheet.hidden || sheet.index === active);
}

export function XlsxPeerlessWorkerEditor(props: PeerlessSessionWorkbookProps) {
  const { t, lang } = useTranslation();
  const collaborationPresence = props.collaboration?.presence ?? props.collaboration?.provider;
  const [cellClipboard] = useState(() => new CellClipboard());
  const rootRef = useRef<HTMLDivElement>(null);
  usePluginGestures(rootRef);
  const scrollRef = useRef<HTMLDivElement>(null);
  const announceRef = useRef<(() => void) | null>(null);
  const gridId = useId();
  const canvasRef = useRef<HTMLCanvasElement>(null);
  const pluginBindingRef = useRef<XlsxPluginHostBinding | null>(null);
  const gateCommitRef = useRef<(draft: InputDraft, target: XlsxRangeTarget) => (() => Promise<string>) | null>(() => null);
  useDocumentLayoutEffect(() => () => pluginBindingRef.current?.host.close('unmounted'), []);
  const conventions = useInputConventions(props.formatLocale, props.formulaLocale, props.file);
  const conventionsRef = useRef(conventions);
  conventionsRef.current = conventions;
  const heldSeparators = useRef<{ value: typeof conventions } | null>(null);
  const holdSeparators = (task: () => void) => {
    const held = { value: conventionsRef.current };
    return () => {
      heldSeparators.current = held;
      try { task(); } finally { heldSeparators.current = null; }
    };
  };
  const propsRef = useRef(props);
  propsRef.current = props;
  /** Where a save goes: the props of the last committed render, asked when the bytes are there. */
  const committed = useRef(props);
  useInsertionEffect(() => { committed.current = props; });
  const [commands] = useState(createXlsxCommandController);
  const [active, setActive, activeRef] = useSyncedState(0);
  const activeSheetId = useRef<string | undefined>(undefined);
  const viewSheetId = useRef<string | undefined>(undefined);
  const [presentation] = useState(() => new WorkerPresentationStore());
  const { setSelection, selectionRef, setView, viewRef, setPainted } = presentation;
  const [catalog, setCatalog, catalogRef] = useSyncedState<WorkbookSheetSummary[]>([]);
  const [zoom, setZoom, zoomRef] = useSyncedState(initialZoomScale(props.initialZoom));
  const [refusal, setRefusal] = useState<{
    code: XlsxCommandFailureCode; detail?: string; message?: string; cause?: XlsxRefusalCause;
  } | null>(null);
  const [selectedChart, setSelectedChart, chartRef] = useSyncedState<SelectedChart | null>(null);
  const [chartPreview, setChartPreview] = useState<ChartDragPreview | null>(null);
  const [chartSheetExtent, setChartSheetExtent] = useState<{ width: number; height: number } | null>(null);
  const [renaming, setRenaming] = useState<number | null>(null);
  const tabsRef = useRef<HTMLDivElement>(null);
  const pendingActivation = useRef<string | null>(null);
  const [, refreshShell] = useReducer((count: number) => count + 1, 0);
  const [formatToken, setFormatTokenState, formatTokenRef] = useSyncedState<string | null>(null);
  const formatSource = useRef<string | null>(null);
  const formatRevision = useRef(0);
  const applyingFormat = useRef<number | null>(null);
  const setFormatToken = (token: string | null) => {
    formatRevision.current++;
    applyingFormat.current = null;
    setFormatTokenState(token);
    if (!token) formatSource.current = null;
  };
  const borderStyle = useRef<BorderStyle | undefined>(undefined);
  const borderColor = useRef<string | undefined>(undefined);
  const [proposals, setProposals, proposalsRef] = useSyncedState<Proposal[]>([]);
  const [proposalsPanelOpen, setProposalsPanelOpen, panelRef] = useSyncedState(false);
  const [replaceOpen, setReplaceOpen] = useState(false);
  const [replaceTarget, setReplaceTarget] = useState<ReplaceDialogTarget | null>(null);
  const replaceReveal = useRef<(cell: XlsxCellAddress) => void>(() => {});
  const [staleFor, setStaleFor] = useState<Record<string, string[]>>({});
  const navigation = useRef(0);
  const [selectionNavigation] = useState(createSelectionDataNavigation);
  const emptySelection = useRef(selectionAt({ row: 0, col: 0 }));
  const causalSelection = useRef<number | null>(null);
  const mutation = useRef(0);
  const sourceRef = useRef<PeerlessWorkerPaintSource | null>(null);
  const echoRef = useRef<WorkerCellEcho | null>(null);
  const picturesRef = useRef<ReturnType<typeof sheetPictures> | null>(null);
  const dragging = useRef(false);
  const [selectionFinished, setSelectionFinished] = useState(0);
  const clickStart = useRef<CellAddr | null>(null);
  const chartDrag = useRef<{ generation: number; sheet: number; id: string; picture?: boolean; zoom: number; x: number; y: number } | null>(null);
  /** Counts the pastes: of two pictures on their way, the newer one is selected. */
  const pastes = useRef(0);
  const nudge = useRef<{ generation: number; sheet: number; id: string; picture?: boolean; dx: number; dy: number } | null>(null);
  const nudgeTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  const revealing = useRef<{ generation: number; navigation: number } | null>(null);
  const flushNudgeRef = useRef<(retained?: boolean) => void>(() => {});
  const keyboardRef = useRef<() => HTMLElement | null>(() => null);
  const beginTyping = useRef<() => boolean>(() => false);
  const focus = useCallback(() => (keyboardRef.current() ?? scrollRef.current)?.focus({ preventScroll: true }), []);
  const nameNavigation = useRef<(cell: CellAddr) => void>(() => {});
  const sheetNavigation = useRef<(sheet: number) => void>(() => {});
  const sheetLayout = useRef(0);
  const navigateFromNameBox = useCallback((cell: CellAddr) => nameNavigation.current(cell), []);
  const draftRef = useRef<WorkerDraftController | null>(null);
  const [bridge] = useState<WorkerEditorApiBridge & XlsxAsyncExportBridge>(() => ({
    coordinator: () => null, readOnly: () => propsRef.current.readOnly ?? false,
    allowHostProposals: () => propsRef.current.allowHostProposals ?? false, focus,
    exportCoordinator: () => coordinatorRef.current, defaultFonts: () => propsRef.current.defaultFonts,
    editorDocument: () => pluginAccess, saved: (bytes) => committed.current.onSave?.(bytes),
    getPositionAtPoint(clientX, clientY) {
      const owner = ownerRef.current;
      const frame = sourceRef.current?.painted;
      if (!owner?.current || owner.retiring || owner.failure || !frame || frame.request.generation !== owner.generation) return null;
      return positionAtPoint(frame.displayList, frame.request.sheet, canvasRef.current, clientX, clientY);
    },
    clearSelection() {
      const owner = ownerRef.current;
      const sheetId = activeSheetId.current;
      if (!owner || !sheetId) return;
      navigation.current++;
      dragging.current = false;
      clickStart.current = null;
      acknowledgedSelection.current = { owner, sheetId, target: JSON.stringify(owner.session.selection), cells: null };
      setSelection(null);
      setSelectedChart(null);
      setChartPreview(null);
      setFormatToken(null);
      draftRef.current?.selectionChanged();
      commands.refresh();
      refreshShell();
    },
    refreshProposals: () => {}, recoverInput: async () => {},
    selectCells: () => false, selectCellsAsync: async () => false, apply: () => {},
  }));
  const { run, error, loading, fonts } = usePeerlessSessionWorkbook(props, commands.store, bridge, {
    backend: 'peerless', formulaLocale: () => conventionsRef.current?.formulaLocale, initialViewport: () => {
      const scroll = scrollRef.current;
      if (!scroll?.clientWidth || !scroll.clientHeight) return undefined;
      return { width: scroll.clientWidth, height: scroll.clientHeight, zoom: zoomRef.current,
        dpr: window.devicePixelRatio || 1, requestGeneration: 0, ...conventions && { formatConventions: conventions } };
    },
  });
  const ownerRef = useRef(run);
  ownerRef.current = run;
  const workerPaint = run && xlsxSessionPaintOf(run.session);
  const paintWithDefaultFonts = useDefaultFonts(run, run?.session.call.decodeFontFace, fonts ? undefined : props.defaultFonts,
    () => { if (run?.current && !run.failure) sourceRef.current?.schedule(); },
    () => { if (canvasRef.current) canvasRef.current.dataset.defaultFonts = 'settled'; },
    fonts ? undefined : props.remoteFonts, fonts ? undefined : props.loadFontFace, fonts, workerPaint || undefined);
  const sheetSelections = useMemo(() => new Map<string, Selection>(), [run]);
  const sheetScrolls = useMemo(() => new Map<string, SheetScroll>(), [run]);
  const pendingSheetReveal = useRef<SheetScroll & { navigation: number } | null>(null);
  const revealedExtent = useRef<{ sheet: number; contentWidth: number; contentHeight: number } | null>(null);
  const neighborFrames = useMemo(() => new Map<number, NeighborFrame>(), [run]);
  const neighborTimer = useRef<ReturnType<typeof setTimeout> | null>(null);
  const neighborRevision = useRef(0);
  const neighborVersion = useRef<string | undefined>(undefined);
  const costlyNeighbors = useMemo(() => new Set<string>(), [run]);
  const scheduleNeighborFrames = useRef(() => {});
  const sheetId = (sheet: number) => (ownerRef.current?.session.editState.sheets ??
    ownerRef.current?.session.state.sheets)?.find((entry) => entry.index === sheet)?.id;
  const sheetSelection = (sheet: number): Selection => {
    const id = sheetId(sheet);
    if (id && id === activeSheetId.current && selectionRef.current) return selectionRef.current;
    const target = ownerRef.current?.session.selection;
    return (id ? sheetSelections.get(id) : undefined) ??
      (target && target.sheetId === id ? commandSelection(target) : null) ?? selectionAt({ row: 0, col: 0 });
  };
  const restoreSheetScroll = (view: WorkbookSheetView) => {
    const id = sheetId(view.sheet);
    viewSheetId.current = id;
    const scroll = scrollRef.current;
    if (!scroll) { setView(view); return; }
    const pending = pendingSheetReveal.current;
    const position = pending?.navigation === navigation.current ? pending : id ? sheetScrolls.get(id) : undefined;
    pendingSheetReveal.current = null;
    const x = position?.x ?? view.initialScrollX;
    const y = position?.y ?? view.initialScrollY;
    const paneFree = view.frozenCols === 0 && view.frozenRows === 0;
    const extentX = paneFree ? view.initialScrollX : 0;
    const extentY = paneFree ? view.initialScrollY : 0;
    const scale = zoomRef.current;
    const width = scroll.clientWidth / scale;
    const height = scroll.clientHeight / scale;
    const extended = extendScrollExtent(scroll, view, {
      x: 0,
      y: 0,
      w: Math.max(extentX && extentX + width, position?.x ? Math.min(position.x + width, position.width ?? 0) : 0),
      h: Math.max(extentY && extentY + height, position?.y ? Math.min(position.y + height, position.height ?? 0) : 0),
    }, scale);
    if (extended.contentWidth !== view.contentWidth || extended.contentHeight !== view.contentHeight) {
      revealedExtent.current = { sheet: view.sheet, contentWidth: extended.contentWidth, contentHeight: extended.contentHeight };
    }
    setView(extended);
    scroll.scrollLeft = x * scale;
    scroll.scrollTop = y * scale;
  };
  const editable = () => Boolean(ownerRef.current?.ready && !ownerRef.current.retiring &&
    !ownerRef.current.failure && !ownerRef.current.readOnly && !propsRef.current.readOnly && !coordinatorRef.current?.readOnly);
  // the resize gesture is installed before its committer so the read-only and
  // failure effects can cancel a pointer that is still down.
  const resizeChartRef = useRef<(edges: ChartResizeEdges) => void>(() => {});
  const { start: startChartResize, cancel: cancelChartResize, nudge: nudgeChartResize,
    active: chartResizeActive } = useChartResizeGesture({
    zoom: () => sourceRef.current?.painted?.request.zoom ?? zoomRef.current,
    constrain: (handle, dx, dy, free) => {
      const selected = chartRef.current;
      const painted = sourceRef.current?.painted;
      const region = selected?.picture && !free ? selectedRegion(painted?.displayList, selected) : null;
      return region && painted && viewRef.current
        ? keepRatio(handle, region.rect, dx, dy, sheetAround(region, painted, viewRef.current, chartSheetExtent)) : [dx, dy];
    },
    preview: setChartPreview,
    commit: (_handle, edges) => resizeChartRef.current(edges),
  });
  // the engine clamps the preview at the far edge of the last cell, not at the
  // used range; read it once per resize gesture.
  const chartResizing = chartPreview?.kind === 'resize';
  useEffect(() => {
    const owner = run;
    if (!selectedChart || !chartResizing || !owner?.ready || !owner.current) {
      setChartSheetExtent(null);
      return;
    }
    let cancelled = false;
    void owner.session.call.cellGeometry(active, SHEET_MAX_ROW, SHEET_MAX_COL)
      .then((geometry) => {
        if (!cancelled) setChartSheetExtent({
          width: geometry.rect.x + geometry.rect.w,
          height: geometry.rect.y + geometry.rect.h,
        });
      })
      .catch(() => { if (!cancelled) setChartSheetExtent(null); });
    return () => { cancelled = true; };
  }, [run, run?.ready, active, selectedChart, chartResizing]);
  /** When a text was last dropped, and when the user last pressed something: its message stays until they go on. */
  const droppedAt = useRef(0);
  const pressedAt = useRef(0);
  /** Counts the keys and presses of the user. */
  const acts = useRef(0);
  const report = useCallback((error: unknown) => {
    if (error instanceof XlsxHostRefusalError) {
      setRefusal({ code: error.code, message: error.message });
    } else if (error instanceof PeerlessWorkerCommandRefusal && error.status.reason === 'read-only') {
      setRefusal({ code: 'read-only' });
    } else if (error instanceof PeerlessWorkerCommandRefusal && error.code === 'edit-unsupported') {
      setRefusal({ code: error.code, cause: error.cause ?? 'other' });
    } else if (error instanceof WorkerInputRefusal && error.code === 'edit-unsupported') {
      setRefusal({ code: error.code, message: error.message });
    } else if (error instanceof WorkerInputRefusal) {
      setRefusal({ code: error.code, detail: error.code === 'sheet-protected' ? undefined : error.message });
    } else if (error instanceof XlsxCommandAdmissionError) setRefusal({ code: error.code });
    else if (deniedClipboard(error)) setRefusal({ code: 'clipboard-denied' });
    else setRefusal({ code: 'input-failed', detail: error instanceof Error ? error.message : String(error) });
  }, []);
  /** A move cancelled with the entry before it says nothing: that entry reports itself. */
  const reportMove = useCallback((error: unknown) => {
    if (!(error instanceof PeerlessWorkerCommandRefusal && error.status.status === 'cancelled')) report(error);
  }, [report]);
  const rangeTarget = (sheet: number, selected: Selection): WorkbookCommandSelection => {
    const sheetId = ownerRef.current?.session.editState.sheets?.find((entry) => entry.index === sheet)?.id ??
      ownerRef.current?.session.state.sheets.find((entry) => entry.index === sheet)?.id;
    if (!sheetId) throw new XlsxCommandAdmissionError('editor-unavailable');
    const range = normalizeRange(selected);
    return { sheetId, range: { kind: 'rowCol', start: { row: range.top, col: range.left },
      end: { row: range.bottom, col: range.right } }, activeCell: { ...selected.anchor } };
  };
  const selectedTarget = () => {
    const owner = ownerRef.current;
    const sheets = owner?.session.editState.sheets ?? owner?.session.state.sheets;
    return selectionRef.current && sheets?.some((sheet) => sheet.index === activeRef.current)
      ? rangeTarget(activeRef.current, selectionRef.current) : undefined;
  };
  const openReplaceDialog = () => {
    const selected = selectedTarget();
    if (!selected || selected.range.kind !== 'rowCol') {
      setReplaceTarget(null);
    } else {
      const { start, end } = selected.range;
      const from = address(start);
      const to = address(end);
      setReplaceTarget({
        sheetId: selected.sheetId,
        range: selected.range,
        label: from === to ? from : `${from}:${to}`,
        activeCell: selected.activeCell,
        sheets: (run?.session.editState.sheets ?? run?.session.state.sheets)?.map((sheet) => ({
          sheetId: sheet.id,
          name: sheet.name,
        })),
      });
      const call = run?.session.call;
      if (call) {
        void Promise.resolve(call.readCells({ ranges: [] })).then((catalog) => {
          setReplaceTarget((current) => current?.sheets && current.sheetId === selected.sheetId
            ? { ...current, sheets: withSheetCatalog(current.sheets, catalog) }
            : current);
        }, () => {});
      }
    }
    setReplaceOpen(true);
  };
  const replaceApi = useMemo<ReplaceDialogApi>(() => ({
    version: () => run?.session.call.version() ?? '',
    find: (request) => {
      const call = run?.session.call;
      if (!call) throw new Error('The editor is not ready.');
      return call.findText(request);
    },
    reveal: (cell) => replaceReveal.current(cell),
    validate: (request): Promise<XlsxValidationResult> => {
      const call = run?.session.call;
      if (!call) throw new Error('The editor is not ready.');
      return call.validateEdits(request);
    },
    apply: (request): Promise<XlsxEditResult> => coordinator.runAfterPendingInput(() =>
      coordinator.command({ kind: 'applyEdits', payload: { args: [request] } }).result.then((status) => {
        if (!status.result) throw new Error('The replacement was not applied.');
        mutation.current += 1;
        return status.result as XlsxEditResult;
      })),
  }), [run]);
  const hidden = () => selectionHidden(sourceRef.current?.painted?.displayList.grid);
  const hiddenForSheet = (sheet: number) => {
    const painted = sourceRef.current?.painted;
    const basis = ownerRef.current?.session.confirmedBasis;
    return selectionHidden(painted?.request.sheet === sheet && painted.version === basis?.version
      ? painted.displayList.grid : undefined);
  };
  const navigationContext = () => {
    const owner = ownerRef.current;
    if (!owner?.current || owner.retiring || owner.failure) return null;
    const basis = owner.session.confirmedBasis;
    return { owner, sheet: activeRef.current, selection: selectionRef.current ?? emptySelection.current, navigation: navigation.current,
      version: `${basis.epoch}:${basis.version}:${owner.session.state.version}` };
  };
  const merges = (context: NavigationContext | null = navigationContext()) => {
    const painted = sourceRef.current?.painted;
    const basis = ownerRef.current?.session.confirmedBasis;
    const visible = painted?.request.sheet === context?.sheet && painted?.version === basis?.version
      ? selectionMerges(painted?.mergedRanges) : undefined;
    return context ? selectionNavigation.merges(context, visible) : selectionMerges(undefined);
  };
  const limits = () => deriveLimits(sourceRef.current?.painted?.displayList ?? null,
    (scrollRef.current?.clientHeight ?? 0) / zoomRef.current);
  const placeSelection = (sheet: number, next: Selection) => {
    const nextId = sheetId(sheet);
    const previousSheet = activeRef.current;
    const previousId = activeSheetId.current;
    if (sheet === previousSheet && nextId === previousId && sameSelection(selectionRef.current, next)) return;
    const scroll = scrollRef.current;
    if ((nextId !== previousId || sheet !== previousSheet) && scroll) {
      const previousView = viewRef.current;
      if (previousId && viewSheetId.current === previousId && previousView?.sheet === previousSheet) {
        sheetScrolls.set(previousId, { x: scroll.scrollLeft / zoomRef.current, y: scroll.scrollTop / zoomRef.current,
          width: previousView.contentWidth, height: previousView.contentHeight });
      }
      const position = nextId ? sheetScrolls.get(nextId) : undefined;
      scroll.scrollLeft = (position?.x ?? 0) * zoomRef.current;
      scroll.scrollTop = (position?.y ?? 0) * zoomRef.current;
    }
    if (nextId !== previousId && previousId && selectionRef.current) {
      sheetSelections.set(previousId, structuredClone(selectionRef.current));
    }
    if (nextId) sheetSelections.set(nextId, structuredClone(next));
    navigation.current += 1;
    activeSheetId.current = nextId;
    setActive(sheet);
    setSelection(structuredClone(next));
    setSelectedChart(null);
    draftController.selectionChanged();
    commands.refresh();
    if (nextId !== previousId && sheet === previousSheet) refreshSheetGeometry(true);
  };
  const geometryKnown = (context: NavigationContext, cell: CellAddr, stable = false) => {
    const painted = sourceRef.current?.painted;
    const basis = ownerRef.current?.session.confirmedBasis;
    if (!stable && coordinator.pending && !coordinator.pendingSelectionGeometryStable) return false;
    if (selectionNavigation.known(context, cell)) return true;
    if (!painted || painted.request.sheet !== context.sheet || painted.version !== basis?.version) return false;
    return selectionFrameContains(painted.displayList.grid, cell);
  };
  const navigationOptions = () => ({
    context: navigationContext,
    activeCell: (selected: Selection) => selected.anchor,
    limits, hidden, merges,
    known: geometryKnown,
    held: (run: () => void) => draftController.holdForField(run),
    query: (context: { sheet: number; selection: Selection }, direction: import('@betteroffice/xlsx').Direction | 'usedRange' | 'rowEnd' | 'merge' | undefined) =>
      ownerRef.current!.session.call.selectionData(context.sheet, context.selection.focus.row, context.selection.focus.col, direction),
    apply: (next: Selection, sheet = activeRef.current) => {
      placeSelection(sheet, next);
      reveal(sheet, next.focus);
      command({ kind: 'select', payload: { selection: rangeTarget(sheet, next) } });
      return true;
    },
  });
  const predict = (sheet: number, next: Selection, replace = false, stable = false) => {
    if (sheet === activeRef.current && sameSelection(selectionRef.current, next)) return;
    void selectionNavigation.select(next, { ...navigationOptions(), known: (context, cell) => geometryKnown(context, cell, stable), apply: (resolved) => {
      placeSelection(sheet, resolved); return true;
    } }, sheet, replace);
  };
  const reveal = (sheet: number, cell: CellAddr, previousZoom?: number) => {
    const owner = ownerRef.current;
    const frame = sourceRef.current?.painted;
    if (!owner?.current || owner.failure) return;
    const scroll = scrollRef.current;
    const rect = frame?.geometry && frame.request.sheet === sheet ? cellRect(frame.geometry, cell.row, cell.col) : null;
    const scale = zoomRef.current;
    const padding = 2 / scale;
    if (previousZoom === undefined && rect && scroll && frame?.request.zoom === scale &&
      frame.request.viewport.x === scroll.scrollLeft / scale && frame.request.viewport.y === scroll.scrollTop / scale &&
      (rect.x === 0 || rect.x >= padding) && (rect.y === 0 || rect.y >= padding) &&
      rect.x + rect.w + padding <= scroll.clientWidth / scale &&
      rect.y + rect.h + padding <= scroll.clientHeight / scale) return;
    const at = navigation.current;
    if (revealing.current?.generation === owner.generation && revealing.current.navigation === at) return;
    const request = { generation: owner.generation, navigation: at };
    revealing.current = request;
    const layout = sheetLayout.current;
    void owner.session.call.cellGeometry(sheet, cell.row, cell.col).then((geometry) => {
      const scroll = scrollRef.current;
      if (!owner.current || ownerRef.current !== owner || navigation.current !== at || sheetLayout.current !== layout || !scroll) return;
      if (previousZoom !== undefined && !cellInViewport(scroll, geometry.rect, previousZoom)) return;
      const view = viewRef.current;
      const id = sheetId(sheet);
      if (!view || view.sheet !== sheet || viewSheetId.current !== id) {
        const { rect } = geometry;
        const target = { ...geometry.scrollPosition, width: rect.x + rect.w, height: rect.y + rect.h };
        if (id) sheetScrolls.set(id, target);
        pendingSheetReveal.current = { navigation: at, ...target };
        scroll.scrollLeft = target.x * zoomRef.current;
        scroll.scrollTop = target.y * zoomRef.current;
        sourceRef.current?.schedule();
        return;
      }
      const scale = zoomRef.current;
      const padding = 2 / scale;
      const extended = extendScrollExtent(scroll, view, {
        ...geometry.rect, w: geometry.rect.w + padding, h: geometry.rect.h + padding,
      }, scale);
      revealedExtent.current = { sheet, contentWidth: extended.contentWidth, contentHeight: extended.contentHeight };
      setView(extended);
      const target = nearestCellScroll(geometry.rect, cell, view, {
        x: scroll.scrollLeft / scale, y: scroll.scrollTop / scale,
        width: scroll.clientWidth / scale, height: scroll.clientHeight / scale,
      }, padding);
      if (id) sheetScrolls.set(id, { ...target, width: extended.contentWidth, height: extended.contentHeight });
      scroll.scrollLeft = target.x * scale;
      scroll.scrollTop = target.y * scale;
      sourceRef.current?.schedule();
    }).catch((error) => {
      if (owner.current && ownerRef.current === owner && navigation.current === at && sheetLayout.current === layout) owner.fail(error);
    }).finally(() => { if (revealing.current === request) revealing.current = null; });
  };
  const revealedZoom = useRef(zoom);
  useLayoutEffect(() => {
    if (revealedZoom.current === zoom) return;
    const previousZoom = revealedZoom.current;
    revealedZoom.current = zoom;
    const selected = selectionRef.current;
    if (selected && !chartRef.current) reveal(activeRef.current, selected.anchor, previousZoom);
  }, [zoom]);
  const requests = useMemo(() => new Map<number, WorkerPaintRequest>(), [run]);
  const pipeCommands = useMemo(() => new Set<number>(), [run]);
  const localPaintSequence = useMemo(() => ({ current: 0 }), [run]);
  const selectionCommands = useMemo(() => new Set<number>(), [run]);
  const selectionRevisions = useMemo(() => new Map<number, number>(), [run]);
  const issued = useMemo(() => new Map<number, PeerlessWorkerCommandInput>(), [run]);
  const inputEvents = useRef<(event: PeerlessWorkerInputEvent, publish?: () => void) => void>(() => {});
  const coordinatorRef = useRef<ReturnType<typeof createPeerlessWorkerInputCoordinator> | null>(null);
  const draftController: WorkerDraftController = useMemo(() => new WorkerDraftController({
    defer: (task, pendingOnly) => pendingOnly || draftController.ownsFocus
      ? selectionNavigation.defer(navigationContext(), task, pendingOnly && !draftController.ownsFocus) :
      selectionNavigation.beforeInput({ ...navigationOptions(), apply: (next) => {
        placeSelection(activeRef.current, next); return true;
      } }, task, () => report(new XlsxCommandAdmissionError('editor-unavailable'))),
    restoreCell: (sheet, cell, apply) => {
      void selectionNavigation.select(selectionAt(cell), { ...navigationOptions(), apply: (next) => {
        placeSelection(sheet, next);
        apply(next.anchor);
        reveal(sheet, next.anchor);
        return true;
      } }, sheet);
    },
    generation: () => run?.generation ?? 0,
    identity: () => `${run?.generation}:${run?.session.commandIdentity.session}:${run?.session.commandIdentity.incarnation}:${run?.session.confirmedBasis.epoch}`,
    valueRevision: () => run?.session.confirmedBasis.version ?? '',
    navigation: () => navigation.current, sheet: () => activeRef.current,
    selection: () => {
      const selected = selectionRef.current;
      const anchor = selected && mergeAnchorCell(selected.anchor, merges());
      return selected && anchor !== selected.anchor ? { ...selected, anchor: anchor! } : selected;
    },
    target: (sheet, row, col) => rangeTarget(sheet, selectionAt({ row, col })),
    resolveSheet: (sheetId) => (run?.session.editState.sheets ?? run?.session.state.sheets)?.find((sheet) => sheet.id === sheetId)?.index,
    editable,
    begin: () => beginTyping.current(),
    formatConventions: () => heldSeparators.current ? heldSeparators.current.value : conventionsRef.current,
    prefill: (sheet, cell) => readWorkerCellInput(run!.session, sheet, address(cell), cell.formatConventions),
    select: (sheet, cell, move) => {
      const base = selectionAt(cell);
      if (sheet !== activeRef.current || !sameSelection(selectionRef.current, base)) predict(sheet, base);
      if (move) {
        let immediate = true;
        selectionNavigation.enqueue({ key: move === 'down' || move === 'up' ? 'Enter' : 'Tab',
          shiftKey: move === 'up' || move === 'left' }, { ...navigationOptions(), apply: (next) => {
          placeSelection(sheet, next); reveal(sheet, next.focus);
          if (!immediate) command({ kind: 'select', payload: { selection: rangeTarget(sheet, next) } });
          return true;
        } });
        immediate = false;
      }
    },
    selectionTarget: selectedTarget,
    dependency: () => causalSelection.current,
    navigate: () => {
      const selected = selectedTarget();
      if (selected) void coordinatorRef.current?.command({ kind: 'select', payload: { selection: selected } }).result.catch(reportMove);
    },
    committed: (ticket) => { void ticket.result.catch(report); commands.refresh(); },
    fail: (error) => run?.fail(error), report, focus,
    leaves: (to) => leavesEditor(to, rootRef.current, commands),
  }), [run]);
  const capture = useCallback((): WorkerPaintRequest | null => {
    const owner = ownerRef.current;
    const scroll = scrollRef.current;
    if (!owner?.current || !scroll?.clientWidth || !scroll.clientHeight || !canvasRef.current || !viewRef.current) return null;
    const scale = zoomRef.current;
    return { generation: owner.generation, sheet: activeRef.current, navigation: navigation.current,
      coversThroughSeq: Math.max(owner.session.throughSeq, coordinatorRef.current?.submittedThroughSeq ?? 0),
      width: scroll.clientWidth, height: scroll.clientHeight, zoom: scale, dpr: window.devicePixelRatio || 1,
      viewport: { x: scroll.scrollLeft / scale, y: scroll.scrollTop / scale,
        width: scroll.clientWidth / scale, height: scroll.clientHeight / scale,
        ...conventionsRef.current && { formatConventions: conventionsRef.current } } };
  }, []);
  const coordinator = useMemo(() => createPeerlessWorkerInputCoordinator({
    generation: () => run?.generation ?? 0, session: () => run?.session ?? null,
    isReady: () => run?.ready ?? false, readOnly: () => propsRef.current.readOnly ?? false,
    allowHostProposals: () => propsRef.current.allowHostProposals ?? false,
    seal: (): InputSeal => {
      if (chartDrag.current || chartResizeActive()) return { refused: 'gesture-active' };
      flushNudgeRef.current();
      return draftController.seal();
    },
    sync: draftController.sync,
    compositionId: () => draftController.compositionId,
    dependency: (draft) => (draft as WorkerNativeDraft).after,
    target: (sheet, row, col) => rangeTarget(sheet, selectionAt({ row, col })),
    draftTarget: (draft) => (draft as WorkerNativeDraft).target,
    gateCommit: (draft, target) => gateCommitRef.current(draft, target),
    frame: () => sourceRef.current?.captureCommandFrame() ?? undefined,
    selectionRevision: () => navigation.current,
    unreadInput: () => draftController.unreadInput || selectionNavigation.holdsInput,
    onEvent: (event, publish) => inputEvents.current(event, publish), onError: (error) => run?.fail(error),
  }), [run, draftController, selectionNavigation]);
  coordinatorRef.current = coordinator;
  draftRef.current = draftController;
  draftController.attach(coordinator);
  const pluginNavigator = useRef<XlsxPluginDocumentAccess['navigator'] | null>(null);
  const pluginNavigation = useRef<{ owner: PeerlessWorkbookSession; sheetId: string;
    clear: boolean; ticket: PeerlessWorkerCommandTicket | null } | null>(null);
  const acknowledgedSelection = useRef<{ owner: PeerlessWorkbookSession; sheetId: string;
    target: string | undefined; cells: Selection | null } | null>(null);
  const [pluginAccess] = useState(() => createPeerlessPluginDocument({
    owner: () => ownerRef.current, coordinator: () => coordinatorRef.current,
    readOnly: () => propsRef.current.readOnly ?? false,
    commands: () => commands,
    selection(owner) {
      const target = owner.session.selection;
      const sheets = owner.session.editState.sheets ?? owner.session.state.sheets;
      const activeSheet = owner.session.editState.activeSheet ?? owner.session.state.activeSheet;
      const sheet = sheets.find((entry) => entry.index === activeSheet);
      const selected = target && sheets.find((entry) => entry.id === target.sheetId);
      const current = sheet ?? selected;
      const projection = acknowledgedSelection.current;
      const cells = projection?.owner === owner && projection.sheetId === current?.id &&
        projection.target === JSON.stringify(target) ? projection.cells
        : target && selected?.id === current?.id ? commandSelection(target) : null;
      return current ? { sheetId: current.id, sheetIndex: current.index,
        cells: chartRef.current ? null : cells,
        chartId: chartRef.current?.id ?? null } : null;
    },
    navigator: {
      selectCells: (...args) => pluginNavigator.current!.selectCells(...args),
      scrollToCell: (...args) => pluginNavigator.current!.scrollToCell(...args),
    },
  }));
  const pluginIdentity = pluginAccess.identity();
  const pluginSelection = pluginIdentity ? pluginAccess.selection!(pluginIdentity) : null;
  const pluginHost = useXlsxPluginHost({ locale: lang, focusRoot: scrollRef, ...props, access: pluginAccess, commands,
    createClients: createPeerlessPluginClients, createGeometry: createPeerlessPluginGeometry,
    readOnly: props.readOnly ?? false, handle: pluginIdentity, selection: pluginSelection, proposals, staleFor,
    proposalsPending: () => coordinator.pending || proposalsPending.current !== null, canvasRef, t,
    selectionPaintReady: (sheet) => {
      const source = sourceRef.current;
      const ready = source?.selectionPaintReady(sheet, activeRef.current) ?? (() => true);
      const sequence = Math.max(0, ...[...requests].filter(([, request]) => request.sheet === sheet).map(([seq]) => seq));
      return () => {
        const painted = source?.painted;
        return ready() && (!sequence || (painted?.request.sheet === sheet &&
          !painted.provisional && (source?.coversThroughSeq ?? -1) >= sequence));
      };
    },
    positionAtPoint: bridge.getPositionAtPoint });
  pluginBindingRef.current = pluginHost;
  const editGate = pluginHost.host;

  /** Whether plugins let the user type into a cell of the active sheet; a protected sheet leaves it to protection. */
  const typingAllowed = useCallback((cell: CellAddr): boolean => {
    const owner = ownerRef.current;
    if (!owner?.ready || !editGate.gatesEdits() || owner.session.editState.selectionEditable === false) return true;
    const sheetId = owner.session.editState.sheets?.find((entry) => entry.index === activeRef.current)?.id ??
      owner.session.state.sheets.find((entry) => entry.index === activeRef.current)?.id;
    return !sheetId || editGate.openGate().cellEditable({ sheetId, row: cell.row, col: cell.col });
  }, [editGate]);

  /** Whether sheet protection refuses writing `ranges` of a protected sheet, which it does before plugins are asked. */
  const lockedBySheet = async (owner: PeerlessWorkbookSession, sheetId: string, ranges: readonly CellRange[]) => {
    const catalog = await owner.session.call.readCells({ ranges: [] });
    const entry = catalog.ok ? catalog.sheets.find((sheet) => sheet.sheetId === sheetId) : undefined;
    if (!catalog.ok || !entry || entry.editable) return false;
    const check = await owner.session.call.validateEdits({ expectVersion: catalog.version,
      steps: ranges.map(({ top, left, bottom, right }) => ({ op: 'setCellInputs' as const,
        inputs: Array.from({ length: bottom - top + 1 }, () => Array<string>(right - left + 1).fill('')),
        target: { sheetId, range: { kind: 'rowCol' as const, start: { row: top, col: left }, end: { row: bottom, col: right } } } })) });
    return !check.ok && check.failure.code === 'locked-target';
  };
  /** Asks the plugins about `edits` in one pass: the inputs to write, or a throw refusing them all. */
  const askPlugins = (sheetId: string, edits: readonly CellInputEdit[], source: XlsxPluginCellCommit['source']) => {
    const cells: XlsxPluginCellRef[] = edits.map(({ row, col }) => ({ sheetId, row, col }));
    if (edits.length > 0 && editGate.editGateStarting()) throw new XlsxHostRefusalError(t('commands.reasons.hostStarting'));
    const refusal = (message: string | null) => new XlsxHostRefusalError(message ?? t('commands.reasons.hostRefused'));
    const pass = editGate.openGate();
    if (!cells.every((cell) => pass.cellEditable(cell))) throw refusal(null);
    return edits.map((edit, index) => {
      const outcome = pass.beforeCellCommit({ ...cells[index], input: edit.input, source });
      if (!outcome.ok) throw refusal(outcome.message);
      return { ...edit, input: outcome.input };
    });
  };
  /** Runs typed writes through the plugins once the worker confirmed protection does not refuse them first. */
  const gateWrites = async (
    owner: PeerlessWorkbookSession, sheetId: string, edits: readonly CellInputEdit[],
    source: XlsxPluginCellCommit['source']
  ): Promise<CellInputEdit[]> => {
    if (edits.length === 0) return [...edits];
    if (await lockedBySheet(owner, sheetId, edits.map(({ row, col }) => ({ top: row, bottom: row, left: col, right: col })))) {
      return [...edits];
    }
    return askPlugins(sheetId, edits, source);
  };
  /**
   * A cut through the plugins: its cells holding content are asked as cleared. Every refusal,
   * sheet protection's first, throws before the clipboard is written.
   */
  const gateCut = async (
    owner: PeerlessWorkbookSession, sheetId: string, range: CellRange, cells: readonly (readonly { input: string }[])[]
  ): Promise<CellInputEdit[]> => {
    const content = cells.flatMap((row, dr) => row.flatMap(({ input }, dc) =>
      input === '' ? [] : [{ row: range.top + dr, col: range.left + dc, input: '' }]));
    if (content.length === 0) return content;
    if (content.length > GATE_CELL_LIMIT) {
      throw new XlsxHostRefusalError(t('commands.reasons.tooManyToCheck', { limit: GATE_CELL_LIMIT }));
    }
    if (await lockedBySheet(owner, sheetId, coverRanges(content))) {
      throw new WorkerInputRefusal(t('commands.reasons.sheetProtected'), false, 'sheet-protected');
    }
    return askPlugins(sheetId, content, 'cut');
  };
  /**
   * A paste through the plugins: each cell whose input it changes is asked once, with the input
   * written there, after protection had its say; any refusal refuses the whole paste. `unasked` is
   * null where protection refuses it, so that no plugin is asked at all.
   */
  const gatePaste = async (
    owner: PeerlessWorkbookSession, sheet: number, sheetId: string, edits: CellInputEdit[]
  ): Promise<{ edits: CellInputEdit[]; unasked: CellInputEdit[] | null }> => {
    if (edits.length === 0 || !editGate.gatesEdits()) return { edits, unasked: [] };
    if (await lockedBySheet(owner, sheetId, coverRanges(edits))) return { edits, unasked: null };
    const moves = formulaMoves(edits);
    const ranges = inputRanges(edits);
    const [moved, read] = await Promise.all([
      moves.items.length ? owner.session.call.translateFormulas(moves.items) : [],
      Promise.all(ranges.map(async (range) => (await owner.session.call.cellInputs(sheet, rangeA1(range))).cells)),
    ]);
    const written = writtenInputs(edits, moves, moved);
    const changed = changedEdits(edits, written, ranges, read);
    if (changed.length > GATE_CELL_LIMIT) {
      throw new XlsxHostRefusalError(t('commands.reasons.tooManyToCheck', { limit: GATE_CELL_LIMIT }));
    }
    return gatedPaste(edits, written, changed, askPlugins(sheetId, changed, 'paste'));
  };
  /** Whether a copied merged cell can be pasted whole, asked before the plugins are: the worker decides again. */
  const pastesBlock = async (owner: PeerlessWorkbookSession, paste: CellPaste, sheet: number, sheetId: string): Promise<boolean> => {
    const { block } = paste, whole = pastedBlock(paste);
    if (!block || !whole || (whole.bottom - whole.top + 1) * (whole.right - whole.left + 1) > GATE_CELL_LIMIT) return false;
    const { call } = owner.session;
    const source = (await call.sheets()).findIndex((entry) => entry.id === paste.sheetId);
    if (source < 0) return false;
    const coversNothing = async (at: number, range: CellRange) => (await call.cellInputs(at, rangeA1(range))).cells
      .every((row, r) => row.every(({ input }, c) => r + c === 0 || input === ''));
    const { merge } = await call.selectionData(source, block.top, block.left, 'merge');
    return merge?.top === block.top && merge.left === block.left && merge.bottom === block.bottom && merge.right === block.right &&
      await coversNothing(source, block) && await coversNothing(sheet, whole) && !await lockedBySheet(owner, sheetId, [whole]);
  };
  /**
   * The cells of `range` that hold content, read inside the used range in bounded chunks; null when
   * more than a clear may change hold content or the area to read is too large.
   */
  const contentCells = async (owner: PeerlessWorkbookSession, sheet: number, range: CellRange, runs?: RowRuns): Promise<CellInputEdit[] | null> => {
    const { usedRange: used } = await owner.session.call.selectionData(sheet, 0, 0, 'usedRange');
    if (!used) return [];
    const top = Math.max(range.top, used.top), bottom = Math.min(range.bottom, used.bottom);
    const left = Math.max(range.left, used.left), right = Math.min(range.right, used.right);
    if (top > bottom || left > right) return [];
    const width = right - left + 1;
    if ((bottom - top + 1) * width > MAX_CLEAR_SCAN_CELLS) return null;
    const rows = Math.max(1, Math.floor(MAX_CLEAR_CELLS / width));
    const content: CellInputEdit[] = [];
    for (let start = top; start <= bottom; start += rows) {
      const end = Math.min(bottom, start + rows - 1);
      const { cells } = await owner.session.call.cellInputs(sheet, rangeA1({ top: start, left, bottom: end, right }));
      collectContent(content, cells, start, left, runs);
      if (content.length > MAX_CLEAR_CELLS) return null;
    }
    return content;
  };
  gateCommitRef.current = (draft, target) => {
    const owner = ownerRef.current;
    if (!owner || !editGate.gatesEdits()) return null;
    return () => gateWrites(owner, target.sheetId, [{ row: draft.row, col: draft.col, input: draft.value }],
      draft.source === 'cell' ? 'cell-editor' : 'formula-bar').then(([edit]) => edit.input);
  };
  const [dockAreaRef, dockArea] = useDockArea(pluginHost.managed);
  useDocumentLayoutEffect(() => {
    const apply = async ([update, ...updates]: Uint8Array[]) => {
      const status = await coordinator.command({ kind: 'applyUpdate',
        payload: { update: update!, ...updates.length ? { updates } : {} } }, { after: null }).result;
      if (status.status !== 'applied' && status.status !== 'noop') throw new Error(status.reason ?? 'Remote update refused');
      const refused = (status.result as { refusedUpdate?: string } | undefined)?.refusedUpdate;
      if (refused) throw new Error(refused);
      return status;
    };
    return run?.session.bindCollaboration?.((update) => apply([update]), apply, async (payload) => {
      const status = await coordinator.command({ kind: 'collabPipe', payload }, { after: null }).result;
      if (status.status !== 'applied' && status.status !== 'noop') throw new Error(status.reason ?? 'Collaboration pipe refused');
      return status;
    });
  }, [run, coordinator]);
  useLayoutEffect(() => { run?.connectRecoveryInput(coordinator, draftController); }, [run, coordinator, draftController]);
  const proposalsRevision = useRef(0);
  const proposalsMutation = useRef(0);
  const proposalsLanded = useRef<{ owner: PeerlessWorkbookSession; revision: number; sequence: number } | null>(null);
  const proposalsPending = useRef<{ owner: PeerlessWorkbookSession; requiredSequence: number; promise: Promise<void> } | null>(null);
  const refreshProposals = useCallback((force = false): Promise<void> => {
    const owner = ownerRef.current;
    if (!owner?.ready || owner.failure || owner.retiring || !isProposalsAvailable()) return Promise.resolve();
    const requiredSequence = force ? coordinator.submittedThroughSeq : proposalsMutation.current;
    if (proposalsPending.current?.owner === owner) {
      proposalsPending.current.requiredSequence = Math.max(proposalsPending.current.requiredSequence, requiredSequence);
      return proposalsPending.current.promise;
    }
    if (force) proposalsRevision.current++;
    if (proposalsLanded.current?.owner === owner && proposalsLanded.current.revision === proposalsRevision.current &&
      proposalsLanded.current.sequence >= proposalsMutation.current) return Promise.resolve();
    const pending = { owner, requiredSequence, promise: Promise.resolve() };
    proposalsPending.current = pending;
    pending.promise = Promise.resolve().then(async () => {
      while (true) {
        if (ownerRef.current !== owner || !owner.current || owner.retiring) throw new XlsxCommandAdmissionError('document-replaced');
        if (owner.failure) throw owner.failure;
        const required = pending.requiredSequence;
        await coordinator.whenApplied(required);
        if (required !== pending.requiredSequence) continue;
        const revision = proposalsRevision.current;
        const ticket = coordinator.command({ kind: 'applyOps', payload: { toolbar: { id: 'refreshProposals', args: null } } },
          { after: null, frame: undefined });
        const status = await ticket.result;
        if (ownerRef.current !== owner || !owner.current || owner.retiring) throw new XlsxCommandAdmissionError('document-replaced');
        if (owner.failure) throw owner.failure;
        const sequence = ticket.seq ?? 0;
        const requiredSequence = Math.max(proposalsMutation.current, pending.requiredSequence);
        if (revision !== proposalsRevision.current || sequence < requiredSequence) {
          const landed = proposalsLanded.current;
          if (landed?.owner === owner && landed.revision === proposalsRevision.current && landed.sequence >= requiredSequence) return;
          continue;
        }
        const result = status.result as { proposals?: Proposal[] } | undefined;
        if (result?.proposals && JSON.stringify(result.proposals) !== JSON.stringify(proposalsRef.current)) {
          setProposals(result.proposals); commands.refresh();
        }
        proposalsLanded.current = { owner, revision, sequence };
        return;
      }
    }).finally(() => { if (proposalsPending.current === pending) proposalsPending.current = null; });
    return pending.promise;
  }, [coordinator, commands]);
  const requestProposals = (force = false) => {
    const owner = ownerRef.current;
    void refreshProposals(force).catch((error) => {
      if (owner?.current && !owner.retiring && !owner.failure && ownerRef.current === owner) report(error);
    });
  };
  const geometryRevision = useRef(0);
  const refreshSheetGeometry = useCallback((paint = false) => {
    const owner = ownerRef.current;
    if (!owner?.ready || owner.failure) return;
    const sheet = activeRef.current;
    const id = activeSheetId.current;
    const revision = ++geometryRevision.current;
    void owner.session.call.sheetView(sheet).then((next) => {
      if (ownerRef.current !== owner || !owner.current || owner.failure ||
        revision !== geometryRevision.current || activeRef.current !== next.sheet || activeSheetId.current !== id) return;
      const changedSheet = viewRef.current?.sheet !== next.sheet || viewSheetId.current !== id;
      const revealed = changedSheet ? null : revealedExtent.current;
      if (revealed?.sheet !== next.sheet) revealedExtent.current = null;
      const view = revealed?.sheet === next.sheet ? {
        ...next,
        contentWidth: Math.max(next.contentWidth, revealed.contentWidth),
        contentHeight: Math.max(next.contentHeight, revealed.contentHeight),
      } : next;
      if (changedSheet) restoreSheetScroll(view);
      else setView(view);
      if (paint || changedSheet) sourceRef.current?.schedule();
    }).catch((error) => {
      if (ownerRef.current === owner && owner.current && !owner.failure && revision === geometryRevision.current) owner.fail(error);
    });
  }, [setView, viewRef, sheetScrolls]);
  const selectionKey = () => {
    const selected = selectionRef.current;
    if (!selected) return '';
    const range = normalizeRange(selected);
    return `${activeRef.current}:${range.top}:${range.left}:${range.bottom}:${range.right}`;
  };
  inputEvents.current = (event, publish) => {
    if (!run?.current || run.failure) return;
    if (event.type === 'dispatched' && event.seq !== null && event.command) {
      const command = event.command;
      issued.set(event.seq, command);
      if (command.kind === 'collabPipe') pipeCommands.add(event.seq);
      const pasted = command.kind === 'applyEdits' ? command.payload.fallbackInputs : undefined;
      const kept = command.kind === 'applyEdits' ? command.payload.fallbackKept : undefined;
      const paste = command.kind === 'applyEdits' && pasted ? command.payload.args[0].steps[0] : undefined;
      const revision = (command.kind === 'editCells' || command.kind === 'applyEdits' && paste) &&
        JSON.stringify(command.payload.selection) === JSON.stringify(selectedTarget())
        ? navigation.current : event.selectionRevision ?? navigation.current;
      selectionRevisions.set(event.seq, revision);
      while (selectionRevisions.size > 256) selectionRevisions.delete(selectionRevisions.keys().next().value!);
      if (command.frame) {
        if (command.kind !== 'collabPipe') localPaintSequence.current = event.seq;
        requests.set(event.seq, { ...command.frame as WorkerPaintRequest,
          navigation: revision, coversThroughSeq: event.seq });
      }
      while (requests.size > 256) requests.delete(requests.keys().next().value!);
      if (command.kind === 'select' || command.kind === 'setActiveSheet' || command.kind === 'undo' || command.kind === 'redo' ||
        'selection' in command.payload) {
        selectionCommands.add(event.seq);
        // Refused, these change nothing, so a draft depends only on what they depended on.
        const keepsActiveCell = command.kind === 'patchRangeStyle' || command.kind === 'setNumberFormat' ||
          command.kind === 'applyFormat' || command.kind === 'applyOps' && 'toolbar' in command.payload;
        // An entry protection refuses takes the moves after it along, but not what is typed there.
        const independent = run.session.editState.selectionEditable === false &&
          (keepsActiveCell || command.kind === 'editCell' || command.kind === 'select' || command.kind === 'setActiveSheet');
        causalSelection.current = independent ? null : keepsActiveCell ? command.afterSeq ?? null : event.seq;
      }
      if (command.kind === 'applyOps' && 'toolbar' in command.payload && command.payload.toolbar.id === 'paintFormat') {
        const target = command.payload.toolbar.target;
        const sheet = run.session.editState.sheets?.find((entry) => entry.id === target?.sheetId)?.index;
        if (sheet !== undefined && target?.range.kind === 'rowCol') formatSource.current =
          `${sheet}:${target.range.start.row}:${target.range.start.col}:${target.range.end.row}:${target.range.end.col}`;
      }
      if (event.draft) {
        echoRef.current?.patch(event.seq, [{ ...event.draft, text: event.draft.value }]);
        draftController.submitted(event.draft, event.seq);
      }
      else if (command.kind === 'editCells') {
        const [sheet, edits] = command.payload.args;
        echoRef.current?.paste(event.seq, sheet, edits);
      }
      else if (pasted && paste?.op === 'copyRange' && paste.target.range.kind === 'rowCol') {
        const sheet = (run.session.editState.sheets ?? run.session.state.sheets)
          .find((entry) => entry.id === paste.target.sheetId)?.index;
        const { start } = paste.target.range;
        const end = pastesMergedCell(paste, pasted) ? start : paste.target.range.end;
        if (sheet !== undefined) echoRef.current?.pasteRange(event.seq, {
          sheet, top: start.row, left: start.col, bottom: end.row, right: end.col,
        }, pasted, kept);
      }
      else if (command.kind === 'applyOps' && 'toolbar' in command.payload && command.payload.toolbar.id === 'clear') {
        const target = command.payload.toolbar.target;
        const sheet = run.session.editState.sheets?.find((entry) => entry.id === target?.sheetId)?.index;
        if (sheet !== undefined && target?.range.kind === 'rowCol') echoRef.current?.clear(event.seq, {
          sheet, top: target.range.start.row, left: target.range.start.col,
          bottom: target.range.end.row, right: target.range.end.col,
        });
      }
      return;
    }
    if (event.type === 'accepted' && event.seq !== null) {
      const command = issued.get(event.seq);
      if (event.status?.committed) {
        cellClipboard.changed();
        const unseen = pressedAt.current < droppedAt.current;
        const remote = command?.kind === 'applyUpdate' || command?.kind === 'collabPipe';
        setRefusal((shown) => unseen || remote && shown?.code === 'sheet-protected' ? shown : null);
      }
      issued.delete(event.seq);
      const refreshed = command?.kind === 'applyOps' && 'toolbar' in command.payload && command.payload.toolbar.id === 'refreshProposals';
      if (command && !refreshed && command.kind !== 'select' && command.kind !== 'setActiveSheet' &&
        command.kind !== 'setReadOnly' && command.kind !== 'applyUpdate' && command.kind !== 'collabPipe' &&
        (event.status?.committed || command.kind === 'rejectProposal' ||
          (command.kind === 'propose' || command.kind === 'acceptProposal' || command.kind === 'undo' || command.kind === 'redo') &&
            event.status?.status === 'applied')) {
        proposalsMutation.current = Math.max(proposalsMutation.current, event.seq);
        requestProposals();
      }
      return;
    }
    if (event.type === 'refused' || event.type === 'cancelled') {
      if (event.status?.reason === 'stale-proposal') { proposalsRevision.current++; requestProposals(); }
      if (event.seq !== null) issued.delete(event.seq);
      if (event.seq !== null) echoRef.current?.refuse(event.seq);
      if (event.type === 'refused' && event.draft) {
        const refused = event.error ?? new PeerlessWorkerCommandRefusal(event.status ?? { seq: event.seq ?? 0, status: 'refused' }, event.target, event.draft);
        if ((refused as { code?: unknown }).code === 'sheet-protected') {
          // The view stays where the user went, and the worker follows it.
          selectionCommands.clear();
          const selected = selectedTarget();
          if (selected) void coordinator.command({ kind: 'setActiveSheet',
            payload: { args: [activeRef.current], target: selected, selection: selected } }).result.catch(reportMove);
          droppedAt.current = performance.now();
          draftController.dropped(event.draft);
        } else draftController.refused(event.seq, event.draft);
        report(refused);
      }
      return;
    }
    if (event.type !== 'coverage') return;
    echoRef.current?.acknowledge(event.ack);
    const ack = event.ack;
    const pendingNavigation = pluginNavigation.current;
    const navigationStatus = pendingNavigation?.owner === run
      ? ack.statuses.find((status) => status.seq === pendingNavigation.ticket?.seq) : undefined;
    if (pendingNavigation?.clear && navigationStatus &&
      (navigationStatus.status === 'applied' || navigationStatus.status === 'noop')) {
      acknowledgedSelection.current = { owner: run, sheetId: pendingNavigation.sheetId,
        target: JSON.stringify(run.session.selection), cells: null };
    } else if (ack.statuses.some((status) => selectionCommands.has(status.seq) &&
      (status.status === 'applied' || status.status === 'noop'))) {
      acknowledgedSelection.current = null;
    }
    let remoteUpdate = false;
    for (const status of ack.statuses) {
      const result = status.result as { remoteUpdate?: boolean; proposals?: Proposal[] } | undefined;
      if (!result?.remoteUpdate) continue;
      remoteUpdate = true;
      cellClipboard.changed();
      proposalsMutation.current = Math.max(proposalsMutation.current, status.seq);
      if (result.proposals) {
        setProposals(result.proposals);
        proposalsLanded.current = { owner: run, revision: proposalsRevision.current, sequence: status.seq };
      }
      commands.refresh();
    }
    const latestSelection = Math.max(0, ...selectionCommands);
    const reconcile = !selectionNavigation.isPending(navigationContext()) && latestSelection > 0 && ack.throughSeq >= latestSelection &&
      selectionRevisions.get(latestSelection) === navigation.current &&
      !draftController.ownsFocus;
    if (ack.editState?.sheets && JSON.stringify(ack.editState.sheets) !== JSON.stringify(catalogRef.current)) {
      const sheets = ack.editState.sheets;
      setCatalog(sheets);
      const kept = sheets.find((entry) => entry.id === activeSheetId.current);
      if (!kept || kept.index !== activeRef.current) sheetLayout.current += 1;
      if (kept && kept.index !== activeRef.current) {
        const previous = activeRef.current;
        geometryRevision.current += 1;
        if (viewSheetId.current === kept.id && viewRef.current?.sheet === previous) {
          setView({ ...viewRef.current, sheet: kept.index });
          if (revealedExtent.current?.sheet === previous) revealedExtent.current = { ...revealedExtent.current, sheet: kept.index };
        }
        setActive(kept.index);
        sourceRef.current?.schedule();
      } else if (!kept && sheets.length > 0) {
        const acknowledged = reconcile && ack.selection ? ack.selection : undefined;
        const fallback = (acknowledged && sheets.find((entry) => entry.id === acknowledged.sheetId)) ??
          sheets.find((entry) => entry.index === run.session.editState.activeSheet) ??
          sheets.find((entry) => entry.index === Math.min(activeRef.current, sheets.length - 1)) ?? sheets[0]!;
        const restored = acknowledged?.sheetId === fallback.id ? commandSelection(acknowledged, selectionRef.current) : null;
        placeSelection(fallback.index, restored ?? sheetSelection(fallback.index));
        queueMicrotask(() => sheetNavigation.current(fallback.index));
      }
    }
    if (ack.selection && reconcile) {
      const target = ack.selection;
      const sheet = run.session.editState.sheets?.find((entry) => entry.id === target.sheetId)?.index;
      const restored = commandSelection(target, selectionRef.current);
      if (sheet !== undefined && restored) predict(sheet, restored);
    } else if (!ack.selection && ack.editState?.activeSheet !== undefined && reconcile && ack.editState.activeSheet !== activeRef.current) {
      predict(ack.editState.activeSheet, sheetSelection(ack.editState.activeSheet));
    }
    publish?.();
    const source = sourceRef.current;
    const frame = ack.frame;
    const frameRequest = frame && requests.get(frame.coversThroughSeq);
    let handled = false;
    if (frame && frameRequest && source) {
      const request = reconcile ? { ...frameRequest, navigation: navigation.current } : frameRequest;
      const localPaint = localPaintSequence.current > source.coversThroughSeq;
      handled = pipeCommands.has(frame.coversThroughSeq) && !localPaint
        ? source.queuePipeFrame(frame, request) : source.install(frame, request);
    }
    let pipe = false;
    for (const seq of pipeCommands) {
      if (seq > (source?.coversThroughSeq ?? 0) && seq <= ack.throughSeq) { pipe = true; break; }
    }
    const covered = pipe && !ack.frame && source?.advanceCoverage(ack.version, ack.throughSeq);
    if (!handled && !covered && (ack.frame || remoteUpdate ||
      pipe && ack.throughSeq >= coordinator.submittedThroughSeq)) source?.schedule();
    for (const seq of pipeCommands) if (seq <= (source?.coversThroughSeq ?? 0)) pipeCommands.delete(seq);
    for (const seq of requests.keys()) if (seq <= (sourceRef.current?.coversThroughSeq ?? 0)) requests.delete(seq);
    for (const seq of selectionCommands) if (seq <= ack.throughSeq) selectionCommands.delete(seq);
    for (const seq of selectionRevisions.keys()) if (seq <= ack.throughSeq) selectionRevisions.delete(seq);
    if (causalSelection.current !== null && causalSelection.current <= ack.throughSeq) causalSelection.current = null;
    if (ack.statuses.some((status) => status.committed && status.status === 'applied')) {
      mutation.current += 1;
      refreshSheetGeometry();
      propsRef.current.onDocumentChange?.({ version: ack.version });
      propsRef.current.onChange?.();
    }
  };

  const pluginReveal = async (owner: PeerlessWorkbookSession, sheet: number, cell: CellAddr,
    align: XlsxRevealAlignment, live: () => boolean, version: string): Promise<XlsxPluginNavigationFailureCode | null> => {
    const revision = navigation.current;
    const painted = sourceRef.current?.painted;
    const id = sheetId(sheet);
    const cachedView = viewRef.current?.sheet === sheet && viewRef.current.version === version && viewSheetId.current === id
      ? viewRef.current : null;
    const rect = painted?.version === version && painted.request.sheet === sheet && painted.geometry
      ? cellRect(painted.geometry, cell.row, cell.col) : null;
    const [geometry, view] = await Promise.all([
      rect && painted ? { version, rect }
        : owner.session.call.cellGeometry(sheet, cell.row, cell.col),
      cachedView ?? owner.session.call.sheetView(sheet),
    ]);
    if (ownerRef.current !== owner || !owner.current || owner.failure || !live() ||
      navigation.current !== revision || activeRef.current !== sheet) return 'unsupported';
    if (geometry.version !== version || view.version !== version || owner.session.confirmedBasis.version !== version) {
      return 'stale-version';
    }
    const scroll = scrollRef.current;
    if (!scroll) return 'layout-unavailable';
    const scale = zoomRef.current;
    const left = scroll.scrollLeft / scale;
    const top = scroll.scrollTop / scale;
    const x = revealAxis(geometry.rect.x + (rect && painted && cell.col >= view.frozenCols ? painted.request.viewport.x : 0),
      geometry.rect.w, cell.col < view.frozenCols, view.frozenWidth, left, scroll.clientWidth / scale - view.frozenWidth, align);
    const y = revealAxis(geometry.rect.y + (rect && painted && cell.row >= view.frozenRows ? painted.request.viewport.y : 0),
      geometry.rect.h, cell.row < view.frozenRows, view.frozenHeight, top, scroll.clientHeight / scale - view.frozenHeight, align);
    const movedX = x !== null && x !== left;
    const movedY = y !== null && y !== top;
    const wantWidth = movedX ? x + scroll.clientWidth / scale : 0;
    const wantHeight = movedY ? y + scroll.clientHeight / scale : 0;
    let edge = { width: wantWidth, height: wantHeight };
    if (wantWidth > view.contentWidth || wantHeight > view.contentHeight) {
      const corner = await owner.session.call.cellGeometry(sheet, SHEET_MAX_ROW, SHEET_MAX_COL).catch(() => undefined);
      if (ownerRef.current !== owner || !owner.current || owner.failure || !live() || navigation.current !== revision ||
        activeRef.current !== sheet || scrollRef.current !== scroll || zoomRef.current !== scale) return 'unsupported';
      if (owner.session.confirmedBasis.version !== version) return 'stale-version';
      edge = corner?.version === version ? sheetEdge(corner) : { width: 0, height: 0 };
    }
    const earlier = revealedExtent.current;
    const revealed = earlier?.sheet === sheet && viewRef.current?.sheet === sheet && viewSheetId.current === id ? earlier : null;
    const base = revealed ? {
      ...view,
      contentWidth: Math.max(view.contentWidth, revealed.contentWidth),
      contentHeight: Math.max(view.contentHeight, revealed.contentHeight),
    } : view;
    const extended = extendScrollExtent(scroll, base, {
      x: 0,
      y: 0,
      w: Math.min(wantWidth, edge.width),
      h: Math.min(wantHeight, edge.height),
    }, scale);
    const grown = extended.contentWidth !== view.contentWidth || extended.contentHeight !== view.contentHeight;
    if (grown) revealedExtent.current = { sheet, contentWidth: extended.contentWidth, contentHeight: extended.contentHeight };
    if (viewRef.current !== view) {
      geometryRevision.current += 1;
      viewSheetId.current = id;
    }
    if (viewRef.current !== view || grown) setView(extended);
    if (movedX) scroll.scrollLeft = x * scale;
    if (movedY) scroll.scrollTop = y * scale;
    if (movedX || movedY || painted?.request.sheet !== sheet || painted.version !== version) sourceRef.current?.schedule();
    return null;
  };
  const pluginNavigate = async (identity: object, target: { sheetId: string; selection?: Selection; row?: number; col?: number },
    align: XlsxRevealAlignment, wantsFocus: boolean, live: () => boolean,
    expectVersion: string): Promise<XlsxPluginNavigationFailureCode | null> => {
    const owner = ownerRef.current;
    if (!owner || owner !== identity || !owner.current || owner.failure || !live()) return 'unsupported';
    const sheet = (owner.session.editState.sheets ?? owner.session.state.sheets).find((entry) => entry.id === target?.sheetId);
    let cell = target?.selection?.anchor ?? { row: target?.row!, col: target?.col! };
    const valid = (value: CellAddr | undefined) => value && Number.isInteger(value.row) && Number.isInteger(value.col) &&
      value.row >= 0 && value.row < 1_048_576 && value.col >= 0 && value.col < 16_384;
    if (!sheet || !valid(cell) || target.selection && !valid(target.selection.focus)) return 'missing-target';
    let pendingNavigation: typeof pluginNavigation.current = null;
    try {
      const context = navigationContext();
      if (target.selection && context) {
        let resolved: Selection | undefined;
        const accepted = await selectionNavigation.select(target.selection, { ...navigationOptions(), apply: (next) => {
          if (!owner.current || owner.failure || !live()) return false;
          resolved = next;
          placeSelection(sheet.index, next);
          return true;
        } }, sheet.index);
        if (!accepted || !resolved || !owner.current || owner.failure || !live()) return 'unsupported';
        target = { ...target, selection: resolved };
        cell = resolved.anchor;
      }
      if (target.selection || sheet.index !== activeRef.current) {
        const selected = target.selection ? rangeTarget(sheet.index, target.selection) : undefined;
        const revision = navigation.current;
        let ticket: PeerlessWorkerCommandTicket | null = null;
        let acknowledgedVersion: string | null = null;
        pendingNavigation = { owner, sheetId: sheet.id, clear: !target.selection,
          ticket: null as PeerlessWorkerCommandTicket | null };
        pluginNavigation.current = pendingNavigation;
        const offAck = owner.session.onAck((ack) => {
          const status = ack.statuses.find((entry) => entry.seq === ticket?.seq);
          if (!status) return;
          acknowledgedVersion = ack.statuses.some((entry) => entry.seq !== ticket?.seq && entry.committed) ||
            !status.committed && ack.version !== expectVersion ? null : ack.version;
        });
        try {
          ticket = coordinator.command({ kind: 'setActiveSheet', payload: { args: [sheet.index],
            target: { sheetId: sheet.id, range: { kind: 'rowCol', start: cell, end: cell } },
            ...(selected ? { selection: selected } : {}), expectVersion } }, {
            frame: undefined,
            dispatch(write) {
              if (ownerRef.current !== owner || !owner.current || owner.failure || !live()) {
                throw new XlsxCommandAdmissionError('document-replaced');
              }
              return write();
            },
          });
          pendingNavigation.ticket = ticket;
          await ticket.result;
          await new Promise<void>((done) => {
            if (!selectionNavigation.defer(navigationContext(), done, false, done)) done();
          });
        } finally { offAck(); }
        if (!acknowledgedVersion || owner.session.confirmedBasis.version !== acknowledgedVersion) return 'stale-version';
        if (ownerRef.current !== owner || !owner.current || owner.failure || !live() ||
          navigation.current > revision + 1 || activeRef.current !== sheet.index ||
          target.selection && !sameSelection(selectionRef.current, target.selection)) return 'unsupported';
        if (!target.selection) setSelection(null);
        expectVersion = acknowledgedVersion;
      }
      const revision = navigation.current;
      const failure = await pluginReveal(owner, sheet.index, cell, align, live, expectVersion);
      if (failure) return failure;
      if (ownerRef.current !== owner || !owner.current || owner.retiring || owner.failure || !live() ||
        navigation.current !== revision || activeRef.current !== sheet.index) return 'unsupported';
      if (owner.session.confirmedBasis.version !== expectVersion) return 'stale-version';
      if (target.selection) {
        flushSync(() => setSelectedChart(null));
        if (ownerRef.current !== owner || !owner.current || owner.retiring || owner.failure || !live() ||
          navigation.current !== revision || activeRef.current !== sheet.index) return 'unsupported';
        if (owner.session.confirmedBasis.version !== expectVersion) return 'stale-version';
        const source = sourceRef.current;
        const painted = source?.painted;
        const request = source?.captureCommandFrame();
        const seq = pendingNavigation?.ticket?.seq;
        if (source && seq && painted && !painted.provisional && painted.version === expectVersion && request &&
          samePaintRequest(painted, { ...request, navigation: painted.request.navigation })) {
          source.install({ ...owner.session.commandIdentity, sheet: request.sheet, viewport: request.viewport,
            requestGeneration: request.requestGeneration!, zoom: request.zoom, dpr: request.dpr,
            version: painted.version, epoch: owner.session.confirmedBasis.epoch, sequence: painted.sequence,
            coversThroughSeq: seq, displayList: painted.displayList, mergedRanges: [...painted.mergedRanges] },
          { ...request, coversThroughSeq: seq });
        }
      }
      if (wantsFocus) focus();
      return null;
    } catch (error) {
      if (error instanceof PeerlessWorkerCommandRefusal) {
        if (error.status.reason === 'stale-version') return 'stale-version';
        if (error.status.reason === 'missing-target' || error.status.reason === 'stale-target') return 'missing-target';
      }
      if (error instanceof RangeError) return 'missing-target';
      throw error;
    } finally {
      if (pluginNavigation.current === pendingNavigation) {
        pluginNavigation.current = null;
        if (ownerRef.current === owner && owner.current && !owner.failure &&
          (activeRef.current !== viewRef.current?.sheet || viewSheetId.current !== activeSheetId.current)) refreshSheetGeometry(true);
      }
    }
  };
  pluginNavigator.current = {
    selectCells: (identity, target, wantsFocus, live, version) => pluginNavigate(identity,
      structuredClone(target), 'nearest', wantsFocus, live, version),
    scrollToCell: (identity, target, align, live, version) => pluginNavigate(identity,
      structuredClone(target), align, false, live, version),
  };

  useDocumentLayoutEffect(() => {
    const cancelGestures = () => {
      if (nudgeTimer.current !== null) clearTimeout(nudgeTimer.current);
      nudgeTimer.current = null;
      nudge.current = null; chartDrag.current = null; dragging.current = false; clickStart.current = null;
      revealing.current = null;
      cancelChartResize();
    };
    pluginHost.beginLoad();
    cancelGestures();
    setRefusal(null); droppedAt.current = 0; presentation.reset();
    activeSheetId.current = undefined;
    viewSheetId.current = undefined;
    pendingSheetReveal.current = null;
    setSelectedChart(null); setChartPreview(null); setFormatToken(null); setProposals([]); setStaleFor({});
    setProposalsPanelOpen(false); formatSource.current = null;
    setCatalog(run?.session.editState.sheets ?? run?.session.state.sheets ?? []);
    navigation.current += 1;
    revealedExtent.current = null;
    causalSelection.current = null;
    proposalsRevision.current++;
    proposalsMutation.current = 0;
    acknowledgedSelection.current = null;
    pluginNavigation.current = null;
    if (!run) return;
    const resolveImage = sheetPictures((assetId) => run.session.call.mediaBytes(assetId),
      () => { if (run.current && !run.failure) sourceRef.current?.schedule(); });
    const mirror = workerPaint && mirrorSessionPaint(workerPaint);
    let mirroredCanvas: HTMLCanvasElement | undefined;
    const clearMirror = mirror && (() => {
      if (mirroredCanvas) xlsxSessionPaintPixels.delete(mirroredCanvas);
      mirroredCanvas = undefined;
    });
    picturesRef.current = resolveImage;
    const source = new PeerlessWorkerPaintSource({
      generation: run.generation, commandIdentity: run.session.commandIdentity,
      capture, isCurrent: () => run.current && !run.failure,
      sentSequence: () => coordinator.submittedThroughSeq,
      requestFrame: async (request) => {
        if (run.ready) await coordinator.whenApplied(Math.min(request.coversThroughSeq ?? 0, coordinator.submittedThroughSeq));
        const coverage = Math.max(request.coversThroughSeq ?? 0, run.session.throughSeq);
        const frame = await run.session.call.frame(request.viewport, { sheet: request.sheet });
        return { ...frame, coversThroughSeq: 'coversThroughSeq' in frame && typeof frame.coversThroughSeq === 'number'
          ? frame.coversThroughSeq : coverage };
      },
      publish(frame) {
        const canvas = canvasRef.current;
        const context = canvas?.getContext('2d');
        if (!canvas || !context) throw new Error('Canvas context is unavailable');
        const request = frame.request;
        canvas.width = Math.round(request.width * request.dpr);
        canvas.height = Math.round(request.height * request.dpr);
        canvas.style.width = `${request.width}px`; canvas.style.height = `${request.height}px`;
        canvas.dataset.defaultFonts = paintWithDefaultFonts(frame.displayList, (list) => {
          paintDisplayList(context, list, request.dpr * request.zoom, undefined, { resolveImage });
          if (mirror) {
            if (mirroredCanvas !== canvas) clearMirror?.();
            mirroredCanvas = canvas;
            mirror(canvas, context, frame.displayList, list, request.dpr * request.zoom, resolveImage);
          }
        }) ? 'settled' : 'pending';
        canvas.dataset.workerSequence = String(frame.sequence);
        canvas.dataset.commandCoverage = String(frame.coversThroughSeq ?? 0);
        canvas.dataset.paintSource = frame.source; canvas.dataset.workerZoom = String(request.zoom);
      },
      onInstalled(frame) {
        for (const seq of pipeCommands) if (seq <= source.coversThroughSeq) pipeCommands.delete(seq);
        for (const seq of requests.keys()) if (seq <= source.coversThroughSeq) requests.delete(seq);
        setPainted(frame);
        const sheetId = (run.session.editState.sheets ?? run.session.state.sheets).find((sheet) => sheet.index === frame.request.sheet)?.id;
        pluginHost.presentGrid(sheetId ? { frame: frame.displayList, version: frame.version,
          sheetId, sheet: frame.request.sheet, zoom: frame.request.zoom, viewport: frame.request.viewport } : null);
        if (frame.coversThroughSeq !== undefined) run.session.markPresented({
          ...run.session.commandIdentity, coversThroughSeq: frame.coversThroughSeq,
        });
        run.firstPaint();
      },
      onCovered(coversThroughSeq) {
        const canvas = canvasRef.current;
        if (canvas) canvas.dataset.commandCoverage = String(coversThroughSeq);
        presentation.advanceCoverage(coversThroughSeq);
        run.session.markPresented({ ...run.session.commandIdentity, coversThroughSeq });
      },
      onError: (error) => run.fail(error),
    });
    sourceRef.current = source;
    const echo = new WorkerCellEcho({ source, context: () => canvasRef.current?.getContext('2d') ?? null,
      withScriptFonts: paintWithDefaultFonts.withScriptFonts, resolveImage });
    echoRef.current = echo;
    const sheet = run.session.editState.activeSheet ?? run.session.state.activeSheet;
    const id = sheetId(sheet);
    activeSheetId.current = id;
    setActive(sheet);
    const openView = (next: WorkbookSheetView) => {
      if (!run.current || run.failure || sourceRef.current !== source ||
        activeRef.current !== next.sheet || activeSheetId.current !== id) return;
      restoreSheetScroll(next);
      const selected = sheetSelection(sheet);
      setSelection(selectionAt({ row: 0, col: 0 }));
      if (!sameSelection(selectionRef.current, selected)) void selectionNavigation.select(selected,
        { ...navigationOptions(), apply: (resolved) => { placeSelection(sheet, resolved); return true; } }, sheet);
    };
    const initial = run.session.initialPaint;
    if (initial) { openView(initial.sheetView); if (!source.installInitial(initial.frame)) source.schedule(); }
    else void run.session.call.sheetView(sheet).then((next) => {
      openView(next); source.schedule();
    }).catch((error) => run.fail(error));
    run.beforeRetire = () => { clearMirror?.(); pluginHost.beginLoad(); cancelGestures(); presentation.cancel(); coordinator.retire(); draftController.dispose(); source.dispose(); resolveImage.dispose(); };
    return () => {
      clearMirror?.();
      cancelGestures(); presentation.cancel();
      echo.dispose(); source.dispose(); resolveImage.dispose(); coordinator.retire(); draftController.dispose();
      if (sourceRef.current === source) sourceRef.current = null;
      if (echoRef.current === echo) echoRef.current = null;
      if (picturesRef.current === resolveImage) picturesRef.current = null;
    };
  }, [run, coordinator, draftController, capture, cancelChartResize, workerPaint]);
  useEffect(() => {
    neighborFrames.clear();
    neighborRevision.current += 1;
  }, [proposals, neighborFrames, conventions]);
  const paintedConventions = useRef(conventions);
  useLayoutEffect(() => {
    if (paintedConventions.current === conventions) return;
    paintedConventions.current = conventions;
    sourceRef.current?.schedule();
  }, [conventions]);
  useEffect(() => {
    const source = sourceRef.current;
    if (!run || !source) return;
    const unregister = source.registerPaintTransaction((painted, publish) => {
      publish();
      const selected = chartRef.current;
      if (selected?.picture && !painted.provisional && painted.request.sheet === activeRef.current) {
        // Gone from the very view that showed it: undone or removed elsewhere, not scrolled away.
        const seen = pictureView(selected.id, painted.request.viewport);
        if (selectedRegion(painted.displayList, selected)) seenPicture.current = seen;
        else if (seenPicture.current === seen) setSelectedChart(null);
      }
      if (!painted.provisional) queueMicrotask(() => { if (arriving.current?.()) arriving.current = null; });
      const canvas = canvasRef.current;
      if (canvas) {
        canvas.dataset.paintedSheet = String(painted.request.sheet);
        canvas.dataset.provisional = painted.provisional ? 'true' : 'false';
      }
      if (!painted.provisional && painted.request.sheet === activeRef.current) scheduleNeighborFrames.current();
    });
    if (source.painted && !source.painted.provisional) scheduleNeighborFrames.current();
    return () => {
      unregister();
      neighborRevision.current += 1;
      if (neighborTimer.current !== null) clearTimeout(neighborTimer.current);
      neighborTimer.current = null;
    };
  }, [run, coordinator, draftController, capture]);

  useEffect(() => {
    if (!run?.current || run.failure) return;
    const scroll = scrollRef.current;
    if (!scroll) return;
    const schedule = () => {
      const source = sourceRef.current;
      const request = capture();
      const frame = source?.painted;
      if (frame && request && (source?.coversThroughSeq ?? -1) >= coordinator.submittedThroughSeq &&
        samePaintRequest(frame, { ...request, navigation: frame.request.navigation })) return;
      source?.schedule();
    };
    const observer = new ResizeObserver(schedule);
    observer.observe(scroll); scroll.addEventListener('scroll', schedule, { passive: true });
    schedule();
    return () => { observer.disconnect(); scroll.removeEventListener('scroll', schedule); };
  }, [run, run?.failure, zoom, capture, coordinator]);
  useEffect(() => {
    if (typeof window.matchMedia !== 'function') return;
    let media: MediaQueryList | undefined;
    const changed = () => {
      sourceRef.current?.schedule(); media?.removeEventListener('change', changed);
      media = window.matchMedia(`(resolution: ${window.devicePixelRatio || 1}dppx)`);
      media.addEventListener('change', changed);
    };
    changed();
    return () => media?.removeEventListener('change', changed);
  }, []);
  useEffect(() => {
    if (!run?.ready || active === viewRef.current?.sheet && viewSheetId.current === activeSheetId.current) return;
    if (pluginNavigation.current?.owner === run && pluginNavigation.current.sheetId ===
      run.session.editState.sheets?.find((sheet) => sheet.index === active)?.id) return;
    refreshSheetGeometry(true);
  }, [run, active, refreshSheetGeometry]);
  const mode = useRef<{ owner: PeerlessWorkbookSession | null; readOnly: boolean; allowHostProposals: boolean }>(
    { owner: null, readOnly: false, allowHostProposals: false });
  useLayoutEffect(() => {
    if (!run?.ready || mode.current.owner === run && mode.current.readOnly === Boolean(props.readOnly) &&
      mode.current.allowHostProposals === Boolean(props.allowHostProposals)) return;
    const previous = mode.current;
    mode.current = { owner: run, readOnly: Boolean(props.readOnly), allowHostProposals: Boolean(props.allowHostProposals) };
    if (previous.owner !== run && Boolean(run.session.editState.readOnly) === Boolean(props.readOnly) && !props.allowHostProposals) return;
    if (props.readOnly) {
      flushNudgeRef.current(true);
      draftController.finish(); setFormatToken(null); chartDrag.current = null; nudge.current = null;
      cancelChartResize();
      setChartPreview(null);
    }
    void coordinator.setReadOnly(Boolean(props.readOnly), props.allowHostProposals).result.catch(report);
  }, [run, run?.ready, props.readOnly, props.allowHostProposals, coordinator, draftController, cancelChartResize]);
  useEffect(() => {
    if (!run?.failure) return;
    echoRef.current?.dispose(); sourceRef.current?.dispose(); picturesRef.current?.dispose();
    coordinator.fail(run.failure); draftController.dispose();
    chartDrag.current = null; nudge.current = null; cancelChartResize();
  }, [run, run?.failure, coordinator, draftController, cancelChartResize]);

  const command = (input: PeerlessWorkerCommandInput) => {
    const frame = sourceRef.current?.captureCommandFrame() ?? undefined;
    const selectionRevision = navigation.current;
    const failed = input.kind === 'select' || input.kind === 'setActiveSheet' ? reportMove : report;
    if (input.kind === 'select' && !draftController.ownsFocus) {
      void coordinator.command(input, { frame, selectionRevision }).result.catch(failed);
    } else void coordinator.runAfterPendingInput(() => coordinator.command(input, { frame, selectionRevision }).result).catch(failed);
  };
  const fillSelection = (source: CellRange, destination: CellRange) => {
    const current = selectionRef.current;
    if (!editable() || !current || draftController.getSnapshot().cell) return;
    const sheet = activeRef.current;
    let target: WorkbookCommandSelection;
    try {
      target = rangeTarget(sheet, current);
    } catch (error) {
      report(error);
      return;
    }
    const from = address({ row: source.top, col: source.left });
    const sourceEnd = address({ row: source.bottom, col: source.right });
    const end = address({ row: destination.bottom, col: destination.right });
    command({ kind: 'fillRange',
      payload: { args: [sheet, from === sourceEnd ? from : `${from}:${sourceEnd}`, `${from}:${end}`], target } });
  };
  const filteredClear = async (owner: PeerlessWorkbookSession, sheet: number, range: CellRange, runs: RowRuns) => {
    const used = reachesSheetEdge(range) ? (await owner.session.call.selectionData(sheet, 0, 0, 'usedRange')).usedRange : null;
    const edits = clearedCells(range, () => used, runs);
    if (!edits) throw new WorkerInputRefusal(t('editor.clearExceedsLimit'));
    return edits;
  };
  const clear = () => {
    const target = selectedTarget();
    const owner = ownerRef.current;
    const selected = selectionRef.current;
    if (!editable() || !target || !owner || !selected) return undefined;
    const cleared: PeerlessWorkerCommandInput = { kind: 'applyOps', payload: { toolbar: { id: 'clear', args: null, target }, selection: target } };
    const sheet = activeRef.current;
    const range = normalizeRange(selected);
    const visibility = hiddenForSheet(sheet);
    const ask = editGate.gatesEdits();
    const hasHidden = visibility.hasHiddenRows(range);
    if (!ask && !hasHidden) { command(cleared); return undefined; }
    const gated = coordinator.runAfterPendingInput(async () => {
      const runs = hasHidden ? await visibility.workerRows(owner.session.call, sheet, range) : undefined;
      if (runs?.length === 0) return [];
      if (ask) {
        const content = await contentCells(owner, sheet, range, runs);
        if (!content) throw new WorkerInputRefusal(t('editor.clearExceedsLimit'));
        const edits = await gateWrites(owner, target.sheetId, content, 'clear-key');
        if (edits.length) return edits;
      }
      return runs ? filteredClear(owner, sheet, range, runs) : null;
    }, 'posted');
    const ticket = coordinator.clipboard(() => gated, (edits) => {
      if (!edits) return cleared;
      if (!edits.length) return null;
      return { kind: 'editCells', payload: { args: [sheet, edits], target, selection: target } };
    }, { frame: sourceRef.current?.captureCommandFrame() ?? undefined, selectionRevision: navigation.current });
    const result = ticket.result.then(() => ticket.seq !== null);
    void result.catch(report);
    return result;
  };
  const clipboardAllowed = (kind: 'copy' | 'cut' | 'paste') => {
    const owner = ownerRef.current;
    return Boolean(owner?.ready && !owner.failure && selectionRef.current && (kind === 'copy' || editable()));
  };
  const clipboardAccess = (kind: 'copy' | 'cut' | 'paste'): { read?: Promise<{ text: string; html?: string | null; picture?: Blob }>; picture?: true; paste?: number; did?: number;
    write?: Promise<void>; resolve?: (blob: Blob) => void; reject?: (error: unknown) => void; refused?: { error: unknown };
    marker?: string } => {
    if (kind === 'paste') {
      const read = readCellClipboard();
      void read.catch(() => {});
      return { read };
    }
    const marker = newClipboardMarker();
    let resolve!: (blob: Blob) => void;
    let reject!: (error: unknown) => void;
    const payload = new Promise<Blob>((done, fail) => { resolve = done; reject = fail; });
    void payload.catch(() => {});
    let write: Promise<void> | undefined;
    let refused: { error: unknown } | undefined;
    try {
      if (typeof ClipboardItem === 'function' && typeof navigator.clipboard?.write === 'function') {
        write = navigator.clipboard.write([new ClipboardItem({ 'text/plain': payload, 'text/html': clipboardHtml({ marker }, payload) })]);
        void write.catch(() => {});
      } else if (kind === 'cut' && typeof navigator.clipboard?.writeText !== 'function') {
        throw new WorkerInputRefusal('Cut requires clipboard write access');
      }
    } catch (error) { refused = { error }; }
    return { write, resolve, reject, refused, marker };
  };
  const plainClipboardAccess = (): ReturnType<typeof clipboardAccess> => {
    const read = navigator.clipboard.readText().then((text) => ({ text, html: null }));
    void read.catch(() => {});
    return { read };
  };
  const reportPicture = (error: unknown) => {
    if (!(error instanceof SheetPictureRefusal)) { report(error); return; }
    setRefusal({ code: 'command-failed', message: t(error.messageKey) });
  };
  /** The keyboard is in another field: of the page around the editor, or of its own chrome. */
  const typesElsewhere = () => {
    const root = rootRef.current;
    if (!root) return true;
    const active = (root.getRootNode() as Document | ShadowRoot).activeElement ?? root.ownerDocument.activeElement;
    return active !== null && active !== root.ownerDocument.body && (isTextField(active) || leavesEditor(active, root, commands));
  };
  const clipboard = (kind: 'copy' | 'cut' | 'paste', access: ReturnType<typeof clipboardAccess>): Promise<unknown> => {
    if (!clipboardAllowed(kind)) {
      const refusal = new XlsxCommandAdmissionError('editor-unavailable');
      access.reject?.(refusal);
      return handledRejection(refusal);
    }
    const owner = ownerRef.current!;
    const selected = selectionRef.current!;
    const sheet = activeRef.current;
    const at = navigation.current;
    const target = rangeTarget(sheet, selected);
    const range = normalizeRange(selected);
    if (kind === 'paste') {
      const accepted = cellClipboard.current;
      let pasted: CellPaste | null = null;
      const held = chartRef.current?.id;
      const paste = access.paste ?? ++pastes.current;
      const did = access.did ?? acts.current;
      const room = capture()?.viewport;
      const ticket = coordinator.clipboard<{ edits: CellInputEdit[]; unasked: CellInputEdit[] | null; next: Selection } | { picture: SheetPicture }>(() => {
        const reading = access.read!;
        const writing = cellClipboard.pending;
        return coordinator.runAfterPendingInput(async () => {
          await writing;
          const { text, html, picture } = await reading;
          if (picture) return { picture: await readSheetPicture(picture instanceof File ? picture : new File([picture], 'image', { type: picture.type }), room) };
          pasted = cellClipboard.paste(owner, text, range, html, sheet, accepted);
          const rows = pasted ? [] : parseCellClipboardText(text);
          const edits: CellInputEdit[] = pasted?.edits ?? [];
          let lastCol = 0;
          if (!pasted) rows.forEach((row, dr) => {
            lastCol = Math.max(lastCol, row.length - 1);
            row.forEach((input, dc) => edits.push({ row: range.top + dr, col: range.left + dc, input }));
          });
          const next: Selection = { anchor: { row: range.top, col: range.left }, focus: {
            row: pasted?.bottom ?? range.top + Math.max(0, rows.length - 1),
            col: pasted?.right ?? range.left + lastCol,
          } };
          const gated = await gatePaste(owner, sheet, target.sheetId, edits);
          if (pasted && gated.unasked && editGate.gatesEdits() && !await pastesBlock(owner, pasted, sheet, target.sheetId)) {
            pasted = { ...pasted, block: undefined };
          }
          return { ...gated, next };
        }, true);
      }, (read) => {
        if ('picture' in read) return { kind: 'addPicture', payload: { args: [sheet, address(selected.anchor), read.picture], target } };
        const { edits, unasked, next } = read;
        if (ownerRef.current === owner && navigation.current === at && !draftController.ownsFocus &&
          !selectionNavigation.isPending(navigationContext())) predict(sheet, next, false, true);
        const selection = rangeTarget(sheet, next);
        const copy = pasted && unasked && copyRangeStep(pasted, edits, pasted.sheetId, target.sheetId, unasked,
          formatsGate(editGate, target.sheetId, edits.length - unasked.length));
        if (copy && pasted?.version) {
          const request = { expectVersion: pasted.version, steps: [copy.step] };
          const payload = { args: [request] as [typeof request], selection, fallbackInputs: copy.inputs,
            ...(copy.kept.length ? { fallbackKept: copy.kept } : {}) };
          return { kind: 'applyEdits', payload };
        }
        return { kind: 'editCells', payload: { args: [sheet, edits], target, selection } };
      });
      const settled = ticket.result.then((status) => {
        if (pasted) cellClipboard.consume(pasted, status.status === 'applied' && status.committed === true);
        const id = (status.result as { pictureId?: string } | undefined)?.pictureId;
        if (!id) return;
        const object = { id, picture: true, movable: true, resizable: true, placeholder: false };
        /** Selects the picture once a frame shows it, unless the user did anything since the paste. */
        const select = () => {
          if (acts.current !== did || ownerRef.current !== owner || navigation.current !== at || paste !== pastes.current || chartRef.current?.id !== held ||
            chartResizeActive() || chartDrag.current || dragging.current ||
            draftController.ownsFocus || selectionNavigation.isPending(navigationContext()) || typesElsewhere()) return true;
          if (!selectedRegion(sourceRef.current?.painted?.displayList, object)) return false;
          flushNudgeRef.current();
          selectObject(object);
          focus();
          return true;
        };
        if (select()) return;
        const page = rootRef.current!.getRootNode() as Document | ShadowRoot;
        const focused = page.activeElement;
        arriving.current = () => page.activeElement !== focused || select();
        reveal(sheet, selected.anchor);
      });
      void settled.catch((error) => { if (!access.picture || ownerRef.current === owner) reportPicture(error); });
      return settled;
    }
    const checkOwner = () => {
      if (ownerRef.current !== owner || !owner.current || owner.retiring) throw new XlsxCommandAdmissionError('document-replaced');
      if (owner.failure) throw owner.failure;
    };
    const { write, resolve, reject, refused, marker } = access;
    if (refused) { reject!(refused.error); report(refused.error); return handledRejection(refused.error); }
    const token = cellClipboard.begin(undefined, marker);
    const copied = coordinator.runAfterPendingInput(async () => {
      checkOwner();
      const range = await copiedSelection(owner.session, sheet, selected);
      const id = () => kind === 'cut' ? target.sheetId
        : owner.session.call.sheets().then((sheets) => sheets[sheet]?.id, () => undefined);
      const cell = normalizeRange(selected);
      const single = kind === 'copy' && cell.top === cell.bottom && cell.left === cell.right;
      const [before, result, merge, after] = await Promise.all([
        id(), owner.session.call.cellInputs(sheet, rangeA1(range)),
        single ? owner.session.call.selectionData(sheet, range.top, range.left, 'merge').then((data) => data.merge, () => null) : null,
        id(),
      ]);
      const sheetId = before === after ? before : undefined;
      checkOwner();
      if (kind === 'cut' && holdsPicture(result.cells)) {
        throw new WorkerInputRefusal(t('commands.reasons.editUnsupportedCellPicture'), false, 'edit-unsupported');
      }
      const cleared = kind === 'cut' && editGate.gatesEdits()
        ? await gateCut(owner, target.sheetId, range, result.cells) : null;
      return { range, block: selectedBlock(cell, merge), cells: result.cells, version: result.version, sheetId, cleared };
    }, kind === 'cut' ? true : 'posted');
    const written = copied.then(async ({ range, block, cells, version, sheetId }) => {
      checkOwner();
      const text = toTsv(cells);
      if (write) { resolve!(new Blob([text], { type: 'text/plain' })); await write; }
      else await navigator.clipboard.writeText(text);
      checkOwner();
      cellClipboard.capture(token, { owner, sheet, sheetId, version, range, block, cells, cut: false, cleared: kind === 'cut' }, Boolean(write));
    });
    cellClipboard.pending = written.catch(() => {});
    if (kind === 'cut') {
      const ticket = coordinator.clipboard(() => written.then(() => copied), ({ cleared }): PeerlessWorkerCommandInput =>
        cleared?.length ? { kind: 'editCells', payload: { args: [sheet, cleared], target, selection: target } }
          : { kind: 'applyOps', payload: { toolbar: { id: 'clear', args: null, target }, selection: target } });
      void ticket.result.catch((error) => { reject!(error); report(error); });
      return ticket.result;
    }
    void written.catch((error) => { reject!(error); report(error); });
    return written;
  };
  const afterNavigation = (task: () => void, cancel: () => void, reads = false) => {
    if (!selectionNavigation.beforeInput({ ...navigationOptions(), apply: (next) => {
      placeSelection(activeRef.current, next); return true;
    } }, task, cancel, reads)) task();
  };
  const clipboardInTurn = (kind: 'copy' | 'cut' | 'paste', access: ReturnType<typeof clipboardAccess>) => {
    if (kind === 'paste') { access.paste = ++pastes.current; access.did = acts.current; }
    const refuse = () => access.reject?.(new XlsxCommandAdmissionError('editor-unavailable'));
    afterNavigation(() => { if (draftController.getSnapshot().cell) refuse(); else void clipboard(kind, access); }, refuse, kind === 'copy');
  };
  const pictureAccess = (picture: File): ReturnType<typeof clipboardAccess> =>
    ({ picture: true, read: Promise.resolve({ text: '', html: null, picture }) });
  const insertPicture = (file: File) => {
    if (draftController.afterComposition(() => insertPicture(file))) return;
    draftController.commit('cell'); draftController.commit('formula'); flushNudge();
    clipboardInTurn('paste', pictureAccess(file));
  };
  const menuClipboard = (kind: 'copy' | 'cut' | 'paste' | 'pastePlainText'): Promise<unknown> => {
    const base = kind === 'pastePlainText' ? 'paste' : kind;
    if (!clipboardAllowed(base) || draftController.getSnapshot().cell) {
      return handledRejection(new XlsxCommandAdmissionError('editor-unavailable'));
    }
    return clipboard(base, kind === 'pastePlainText' ? plainClipboardAccess() : clipboardAccess(base));
  };
  const settledFor = (owner: NonNullable<typeof run>) => ownerRef.current === owner && owner.ready && owner.current &&
    !owner.retiring && !owner.failure && !coordinator.pending && !draftController.ownsFocus &&
    owner.session.throughSeq >= coordinator.submittedThroughSeq;
  const proposalState = () => `${proposalsRevision.current}:${proposalsMutation.current}`;
  const prefetchNeighborFrames = async (owner: NonNullable<typeof run>, revision: number) => {
    const version = owner.session.confirmedBasis.version;
    const proposalsAt = proposalState();
    neighborVersion.current = version;
    const live = () => revision === neighborRevision.current && settledFor(owner) &&
      owner.session.confirmedBasis.version === version && proposalState() === proposalsAt;
    const sheets = shownSheets(catalogRef.current, activeRef.current);
    const at = sheets.findIndex((entry) => entry.index === activeRef.current);
    const neighbors = at < 0 ? [] : [sheets[at + 1], sheets[at - 1]].filter(
      (entry): entry is WorkbookSheetSummary => entry !== undefined);
    for (const index of [...neighborFrames.keys()]) {
      if (!neighbors.some((entry) => entry.index === index)) neighborFrames.delete(index);
    }
    for (const neighbor of neighbors) {
      const current = capture();
      if (!current || !live()) return;
      if (costlyNeighbors.has(neighbor.id)) continue;
      const cached = neighborFrames.get(neighbor.index);
      const position = sheetScrolls.get(neighbor.id);
      if (cached && cached.sheetId === neighbor.id && cached.paint.version === version && cached.proposals === proposalsAt &&
        (!position || position.x === cached.request.viewport.x && position.y === cached.request.viewport.y) &&
        cached.request.generation === current.generation && cached.request.zoom === current.zoom &&
        cached.request.dpr === current.dpr && cached.request.width === current.width &&
        cached.request.height === current.height) continue;
      neighborFrames.delete(neighbor.index);
      const view = await owner.session.call.sheetView(neighbor.index);
      if (!live() || view.sheet !== neighbor.index) return;
      const started = performance.now();
      const frame = await owner.session.call.frame({ ...current.viewport, x: position?.x ?? view.initialScrollX,
        y: position?.y ?? view.initialScrollY },
      { sheet: neighbor.index });
      if (performance.now() - started > NEIGHBOR_FRAME_BUDGET_MS) {
        costlyNeighbors.add(neighbor.id);
        continue;
      }
      if (!live() || frame.version !== version || frame.sheet !== neighbor.index) return;
      neighborFrames.set(neighbor.index, { sheetId: neighbor.id, proposals: proposalsAt,
        request: { ...current, sheet: neighbor.index, viewport: { ...frame.viewport } },
        paint: { displayList: frame.displayList, mergedRanges: frame.mergedRanges ?? [], version: frame.version } });
      paintWithDefaultFonts.preload(frame.displayList, live);
    }
  };
  scheduleNeighborFrames.current = () => {
    const owner = ownerRef.current;
    if (neighborTimer.current !== null) clearTimeout(neighborTimer.current);
    neighborTimer.current = null;
    const revision = ++neighborRevision.current;
    if (!owner) return;
    neighborTimer.current = setTimeout(() => {
      neighborTimer.current = null;
      if (revision === neighborRevision.current && settledFor(owner)) {
        void prefetchNeighborFrames(owner, revision).catch(() => {});
      }
    }, neighborVersion.current === undefined || neighborVersion.current === owner.session.confirmedBasis.version
      ? NEIGHBOR_FRAME_DELAY_MS : NEIGHBOR_FRAME_EDIT_DELAY_MS);
  };
  const paintNeighborFrame = (sheet: number) => {
    const owner = ownerRef.current;
    const source = sourceRef.current;
    const entry = neighborFrames.get(sheet);
    if (!owner || !source || !entry || entry.sheetId !== sheetId(sheet) || !settledFor(owner) ||
      entry.paint.version !== owner.session.confirmedBasis.version || entry.proposals !== proposalState()) return;
    const request = capture();
    if (request && sameFrameRequest(entry.request, request)) source.installProvisional(entry.paint, request);
  };
  const navigate = (sheet: number, next?: Selection) => {
    if (!run?.ready || run.failure || draftController.isComposing('cell') || draftController.isComposing('formula')) return;
    draftController.commit('cell'); draftController.commit('formula');
    const selected = next ?? sheetSelection(sheet);
    selectionNavigation.select(selected, { ...navigationOptions(), apply: (resolved) => {
      const target = rangeTarget(sheet, resolved);
      const switching = sheet !== activeRef.current;
      placeSelection(sheet, resolved);
      if (next) reveal(sheet, resolved.anchor);
      else if (switching) paintNeighborFrame(sheet);
      command({ kind: 'setActiveSheet', payload: { args: [sheet], target, selection: target } });
      return true;
    } }, sheet, true);
  };
  nameNavigation.current = (cell) => { navigate(activeRef.current, selectionAt(cell)); focus(); };
  sheetNavigation.current = (sheet) => { if (sheet === activeRef.current) navigate(sheet); };
  replaceReveal.current = (cell) => {
    const sheets = run?.session.editState.sheets ?? run?.session.state.sheets;
    const sheet = sheets?.find((entry) => entry.id === cell.sheetId)?.index;
    if (sheet !== undefined) navigate(sheet, selectionAt({ row: cell.row, col: cell.col }));
  };
  const moveChart = (sheet: number, { id, picture }: Pick<SelectedChart, 'id' | 'picture'>, dx: number, dy: number, retained = false, generation = run?.generation) => {
    if (!run?.ready || !run.current || run.retiring || generation !== run.generation || run.failure ||
      !retained && !editable() || dx === 0 && dy === 0) return;
    const target = rangeTarget(sheet, selectionRef.current ?? selectionAt({ row: 0, col: 0 }));
    command({ kind: picture ? 'movePicture' : 'moveChart', payload: { args: [sheet, id, dx, dy], target } });
    setChartPreview(null);
  };
  resizeChartRef.current = (edges) => {
    const selected = chartRef.current;
    if (!selected) return;
    const generation = run?.generation;
    if (!run?.ready || !run.current || run.retiring || generation !== run.generation || run.failure || !editable()) return;
    const sheet = activeRef.current;
    const target = rangeTarget(sheet, selectionRef.current ?? selectionAt({ row: 0, col: 0 }));
    setChartPreview(null);
    command({ kind: selected.picture ? 'resizePicture' : 'resizeChart', payload: { args: [sheet, selected.id, edges], target } });
  };
  const removePicture = (): Promise<unknown> | undefined => {
    const selected = chartRef.current;
    if (!selected?.picture || !run?.ready || !run.current || run.failure || !editable()) return undefined;
    const sheet = activeRef.current;
    const target = rangeTarget(sheet, selectionRef.current ?? selectionAt({ row: 0, col: 0 }));
    flushNudge();
    dropChart();
    focus();
    const removed = coordinator.runAfterPendingInput(() => coordinator.command({ kind: 'removePicture',
      payload: { args: [sheet, selected.id], target } }).result);
    void removed.catch(report);
    return removed;
  };
  const pictureInput = useRef<HTMLInputElement>(null);
  const seenPicture = useRef('');
  /** Selects a picture that is in the workbook, but in no frame yet. */
  const arriving = useRef<(() => boolean) | null>(null);
  const flushNudge = (retained = false) => {
    const pending = nudge.current;
    nudge.current = null;
    if (nudgeTimer.current !== null) clearTimeout(nudgeTimer.current);
    nudgeTimer.current = null;
    if (pending) moveChart(pending.sheet, pending, pending.dx, pending.dy, retained, pending.generation);
  };
  flushNudgeRef.current = flushNudge;
  const gestures = useRef({ moveChart, flushNudge });
  gestures.current = { moveChart, flushNudge };
  useEffect(() => {
    const stop = (event: globalThis.MouseEvent) => {
      const selecting = dragging.current;
      dragging.current = false;
      if (selecting && event.button === 0) setSelectionFinished((revision) => revision + 1);
      const drag = chartDrag.current;
      chartDrag.current = null;
      if (drag && event.button === 0) gestures.current.moveChart(drag.sheet, drag,
        (event.clientX - drag.x) / drag.zoom, (event.clientY - drag.y) / drag.zoom, false, drag.generation);
      else setChartPreview(null);
    };
    const cancel = () => { dragging.current = false; chartDrag.current = null; setChartPreview(null); gestures.current.flushNudge(); };
    window.addEventListener('mouseup', stop); window.addEventListener('blur', cancel);
    return () => {
      window.removeEventListener('mouseup', stop); window.removeEventListener('blur', cancel);
      if (nudgeTimer.current !== null) clearTimeout(nudgeTimer.current);
    };
  }, []);

  /** A message that something failed no longer holds once the workbook is saved. */
  const saved = useCallback(() => setRefusal((shown) => shown?.code === 'command-failed' ? null : shown), []);
  const reportOutputError = useCallback((error: unknown) => {
    try {
      if (ownerRef.current?.ready) propsRef.current.onError?.(asError(error), { recoverable: true });
      else propsRef.current.onError?.(asError(error));
    } catch {}
  }, []);
  const [slowSave, watchSave] = useSlowSave(run, error);
  const requestSave = useSaveRequest({
    document: () => ownerRef.current?.current ? ownerRef.current : null,
    onSaveRequest: props.onSaveRequest,
    fail(error) {
      if (coordinator.error) return commandReason('command-failed', { translate: t }).message;
      reportOutputError(error);
      const message = t('editor.failedToSave' as string as TranslationKey);
      setRefusal({ code: 'command-failed', message });
      return message;
    },
  });
  usePeerlessWorkerXlsxCommands(commands, {
    requestSave(save) {
      const request = requestSave(save);
      if (run && !run.failure) watchSave(request);
      return request;
    },
    session: () => run?.session ?? null, coordinator,
    status: () => run?.ready ? 'ready' : run && !run.failure || loading ? 'loading' : 'empty',
    readOnly: () => propsRef.current.readOnly ?? false,
    allowHostProposals: () => propsRef.current.allowHostProposals ?? false, collaborative: () => propsRef.current.collaboration !== undefined,
    generation: () => run?.generation ?? 0, mutation: () => mutation.current,
    selection: () => selectedTarget() ?? null,
    hidden: hiddenForSheet,
    frame: () => sourceRef.current?.captureCommandFrame() ?? undefined,
    selectionRevision: () => navigation.current,
    view: () => ({ sheet: activeRef.current, selection: selectionRef.current, chartSelected: chartRef.current !== null, pictureSelected: chartRef.current?.picture,
      zoom: zoomRef.current, capturedFormat: null, borderStyle: borderStyle.current, borderColor: borderColor.current,
      proposals: proposalsRef.current, proposalsAvailable: isProposalsAvailable(), proposalsPanelOpen: panelRef.current,
      pngExport: run?.session.pngExport === true }),
    fontFamilies: propsRef.current.fontFamilies,
    formatToken: () => formatTokenRef.current,
    formatRevision: () => formatRevision.current,
    setFormatToken,
    setZoom: (scale) => setZoom(scale),
    setBorderStyle: (value) => { borderStyle.current = value; }, setBorderColor: (value) => { borderColor.current = value; },
    setProposalsPanelOpen: (open) => { setProposalsPanelOpen(open); if (open) requestProposals(true); },
    setReplaceOpen: (open) => { if (open) openReplaceDialog(); else setReplaceOpen(false); },
    markStale: (id, cells) => setStaleFor(({ [id]: _removed, ...rest }) => cells ? { ...rest, [id]: cells } : rest),
    refreshProposals: () => requestProposals(), i18n: () => propsRef.current.i18n, translate: t,
    fail: (error) => run?.fail(error), afterPaint: () => coordinator.whenPresented().then(() => true, () => false),
    deliver(bytes) {
      const { onSave, downloadOnSave, fileName } = committed.current;
      onSave?.(bytes);
      saved();
      if (downloadOnSave ?? !onSave) {
        downloadWorkbook(bytes, fileName ?? 'workbook.xlsx');
      }
    },
    outputFailed: reportOutputError,
    printed: () => setRefusal((shown) => shown?.code === 'render-failed' ? null : shown),
    exportFonts: (requests) => editorExportFaces(requests, run?.session.call.decodeFontFace, propsRef.current.defaultFonts, undefined, fonts),
    openPicture: () => pictureInput.current?.click(),
    removePicture,
    deliverPng(bytes) {
      const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: 'image/png' }));
      const anchor = document.createElement('a');
      anchor.href = url;
      anchor.download = `${(propsRef.current.fileName ?? 'workbook.xlsx').replace(/\.xlsx$/i, '')}.png`;
      document.body.appendChild(anchor); anchor.click(); anchor.remove(); URL.revokeObjectURL(url);
    },
    focusGrid: focus, refuse: (reason) => setRefusal(reason.code === 'edit-unsupported' || reason.code === 'command-failed'
      ? { code: reason.code, message: reason.message } : { code: reason.code as XlsxCommandFailureCode }),
    menu: {
      clipboard: menuClipboard,
      clear: () => clear() ?? Promise.resolve(),
      beginRename: () => setRenaming(activeRef.current),
      activate: (name) => { pendingActivation.current = name.toLowerCase(); refreshShell(); },
    },
  });
  useCommandShortcuts(commands, rootRef, props);
  useEffect(() => {
    const name = pendingActivation.current;
    const entry = name === null ? undefined : catalog.find((sheet) => sheet.name.toLowerCase() === name);
    if (!entry) return;
    pendingActivation.current = null;
    if (entry.index !== activeRef.current || entry.id !== activeSheetId.current) navigate(entry.index);
  });
  const selectObject = (object: SelectedChart) => {
    const painted = sourceRef.current?.painted;
    if (object.picture && painted && selectedRegion(painted.displayList, object)) seenPicture.current = pictureView(object.id, painted.request.viewport);
    setSelectedChart(object);
  };
  const selectAtPoint = (request: { x: number; y: number }) => {
    const { cell, chart } = point({ clientX: request.x, clientY: request.y });
    if (chart) {
      selectObject(chart);
      return null;
    }
    if (!cell) return null;
    const sheet = activeRef.current;
    const covers = () => {
      const range = selectionRef.current ? normalizeRange(selectionRef.current) : null;
      return !chartRef.current && range !== null && activeRef.current === sheet &&
        cell.row >= range.top && cell.row <= range.bottom && cell.col >= range.left && cell.col <= range.right;
    };
    if (!covers()) {
      setSelectedChart(null);
      const next = selectionAt(mergeAnchorCell(cell, merges()));
      predict(sheet, next, true);
      command({ kind: 'select', payload: { selection: rangeTarget(sheet, next) } });
    }
    return covers;
  };

  const gridMenu = useContextMenu({
    surface: scrollRef,
    subscribe: commands.store.subscribe,
    keyboardPoint: () => {
      const selected = selectionRef.current;
      const frame = sourceRef.current?.painted;
      const canvas = canvasRef.current;
      const object = selectedRegion(frame?.displayList, chartRef.current);
      const rect = object ? object.rect : selected && frame?.geometry ? cellRect(frame.geometry, selected.focus.row, selected.focus.col) : null;
      if (!rect || !canvas || !frame) return null;
      const box = canvas.getBoundingClientRect();
      return { x: box.left + (rect.x + rect.w / 2) * frame.request.zoom, y: box.top + (rect.y + rect.h) * frame.request.zoom };
    },
    resolve: (request) => {
      if (!run?.ready || run.failure || inPluginChrome(request.target)) return null;
      if (draftController.cellInput?.contains(request.target as Node)) return null;
      const ready = request.modality === 'pointer' ? selectAtPoint(request) : chartRef.current ? null : () => true;
      const object = chartRef.current;
      if (object?.picture) return { label: t('a11y.picture'), testId: 'xlsx-picture-menu',
        entries: () => guardEntries(xlsxContextMenuEntries('picture', commands.store, t), () => chartRef.current === object) };
      if (!ready) return null;
      return { label: t('editor.cellMenuLabel'), testId: 'xlsx-cell-menu',
        entries: () => guardEntries(xlsxContextMenuEntries('cell', commands.store, t), ready) };
    },
  });
  const tabMenu = useContextMenu({
    surface: tabsRef,
    subscribe: commands.store.subscribe,
    keyboardPoint: () => {
      const tab = tabsRef.current?.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]');
      const box = tab?.getBoundingClientRect();
      return box ? { x: box.left, y: box.top } : null;
    },
    resolve: (request) => {
      if (!run?.ready || run.failure || renaming !== null) return null;
      const tab = request.target instanceof Element ? request.target.closest<HTMLElement>('[role="tab"]') : null;
      const index = Number(tab?.dataset.sheetIndex);
      if (!tab || !Number.isInteger(index)) return null;
      const id = sheetId(index);
      if (index !== activeRef.current || id !== activeSheetId.current) navigate(index);
      const ready = () => activeRef.current === index && activeSheetId.current === id;
      return { label: t('editor.sheetTabMenuLabel'), testId: 'xlsx-sheet-tab-menu',
        entries: () => guardEntries(xlsxContextMenuEntries('sheetTab', commands.store, t), ready) };
    },
  });
  const renameDone = useRef(false);
  const selectHeader = (axis: 'col' | 'row', index: number, extend: boolean) => {
    const sheet = activeRef.current;
    const from = extend ? selectionRef.current : null;
    // A header press spans the sheet's own extent, and a shifted press spans
    // from the anchor's track to the pressed one. It bypasses the cell
    // navigation on purpose: a merged cell inside the track must not snap the
    // anchor away from the pressed header, and selecting a track must not
    // scroll the sheet.
    const first = axis === 'col' ? from?.anchor.col ?? index : from?.anchor.row ?? index;
    const track = axis === 'col'
      ? { top: 0, left: Math.min(first, index), bottom: XLSX_MAX_ROWS - 1, right: Math.max(first, index) }
      : { top: Math.min(first, index), left: 0, bottom: Math.max(first, index), right: XLSX_MAX_COLUMNS - 1 };
    const corner = axis === 'col' ? { row: 0, col: index } : { row: index, col: 0 };
    const next: Selection = from
      ? { anchor: from.anchor, focus: corner, range: track }
      : { ...selectionAt(corner), range: track };
    placeSelection(sheet, next);
    command({ kind: 'select', payload: { selection: rangeTarget(sheet, next) } });
  };
  const endChartGesture = () => { chartDrag.current = null; cancelChartResize(); setChartPreview(null); };
  const dropChart = () => { endChartGesture(); setSelectedChart(null); };
  /**
   * The corner above the row numbers selects the whole sheet, the same raw
   * path as a header press: the range is the sheet's own extent, not the
   * painted window's, and the host hears the selection as one `select`.
   */
  const onSelectAll = () => {
    if (!run?.ready || run.failure) return;
    draftController.commit('cell'); draftController.commit('formula'); flushNudge();
    dropChart();
    const sheet = activeRef.current;
    const next: Selection = {
      anchor: { row: 0, col: 0 },
      focus: { row: 0, col: 0 },
      range: { top: 0, left: 0, bottom: XLSX_MAX_ROWS - 1, right: XLSX_MAX_COLUMNS - 1 },
    };
    placeSelection(sheet, next);
    command({ kind: 'select', payload: { selection: rangeTarget(sheet, next) } });
    focus();
  };
  const onHeaderMouseDown = (axis: 'col' | 'row', index: number, event: MouseEvent) => {
    if (event.button !== 0 || fromPlugin(event) || !run?.ready || run.failure ||
      draftController.cellInput?.contains(event.target as Node)) return;
    const press = () => {
      draftController.commit('cell'); draftController.commit('formula'); flushNudge();
      dropChart();
      selectHeader(axis, index, event.shiftKey);
      focus();
    };
    const sheet = activeRef.current;
    if (!draftController.afterComposition(() => { if (activeRef.current === sheet) press(); })) press();
    // the labels are not focusable: the press's default action would blur the grid again.
    event.preventDefault();
  };
  const onHeaderResize = (axis: 'col' | 'row', index: number, size: number,
    run?: { at: number; count: number }) => {
    if (run && ((axis === 'row' && run.count >= XLSX_MAX_ROWS) || (axis === 'col' && run.count >= XLSX_MAX_COLUMNS))) return;
    if (!editable() || !Number.isFinite(size)) return;
    const sheet = activeRef.current;
    // the drag is measured in pixels; the engine stores characters and points.
    // A whole-run drag is one transaction, so undo takes it back in one step.
    const ops = run
      ? Array.from({ length: run.count }, (_, offset) => axis === 'col'
        ? { type: 'setColWidth', sheet, col: run.at + offset, width: columnWidthFromPx(size) }
        : { type: 'setRowHeight', sheet, row: run.at + offset, height: rowHeightFromPx(size) })
      : [axis === 'col'
        ? { type: 'setColWidth', sheet, col: index, width: columnWidthFromPx(size) }
        : { type: 'setRowHeight', sheet, row: index, height: rowHeightFromPx(size) }];
    command({ kind: 'applyOps', payload: { args: [ops] } });
  };
  // keyed on the session: the first render has run === null, and a `[]` memo
  // would freeze that closure so the `!run?.ready` guard never passed again.
  const headerHandlers = useMemo<SheetGridHeaderHandlers>(
    () => ({ onHeaderMouseDown, onHeaderResize, onSelectAll, onHeaderPress: dropChart,
      // a drag from an unselected header extends from the anchor the press set;
      // the press already committed the drafts and took focus.
      onHeaderDragSelect: (axis, index) => {
        if (!run?.ready || run.failure) return;
        selectHeader(axis, index, true);
      },
    }), [run]);
  const headerMenu = useContextMenu({
    // the bands are siblings of the scroller, so their contextmenu never
    // reaches a listener bound to scrollRef; the editor root sees both.
    surface: rootRef,
    subscribe: commands.store.subscribe,
    resolve: (request) => {
      if (!run?.ready || run.failure || inPluginChrome(request.target)) return null;
      if (draftController.cellInput?.contains(request.target as Node)) return null;
      const band = request.target instanceof Element
        ? request.target.closest<HTMLElement>('[data-testid="xlsx-column-headers"], [data-testid="xlsx-row-headers"]')
        : null;
      if (!band) return null;
      const axis = band.dataset.testid === 'xlsx-column-headers' ? 'columnHeader' : 'rowHeader';
      const track = request.target instanceof Element
        ? request.target.closest<HTMLElement>('[data-col], [data-row]') : null;
      const index = Number(axis === 'columnHeader' ? track?.dataset.col : track?.dataset.row);
      if (!track || !Number.isInteger(index)) return null;
      dropChart();
      selectHeader(axis === 'columnHeader' ? 'col' : 'row', index, false);
      // freezing reads the frame the bands painted, so the split matches what
      // the user sees rather than a request the editor has not drawn yet; the
      // apply re-checks the sheet because the menu can outliven a navigation.
      const freezeTarget = (): XlsxContextFreezeTarget | undefined => {
        const frame = sourceRef.current?.painted;
        if (!frame || frame.request.sheet !== activeRef.current) return undefined;
        return {
          rows: frame.displayList.grid?.frozenRows ?? 0,
          cols: frame.displayList.grid?.frozenCols ?? 0,
          index,
          apply: (rows, cols) => {
            if (!editable() || frame.request.sheet !== activeRef.current) return;
            const sheet = activeRef.current;
            command({ kind: 'applyOps', payload: { args: [[{
              type: 'setFreezePane', sheet,
              pane: rows === 0 && cols === 0 ? null : { rows, cols, top_left: { row: rows, col: cols } },
            }]] } });
          },
        };
      };
      return { label: t(axis === 'columnHeader' ? 'editor.columnHeaderMenuLabel' : 'editor.rowHeaderMenuLabel'),
        testId: axis === 'columnHeader' ? 'xlsx-column-header-menu' : 'xlsx-row-header-menu',
        returnFocus: focus,
        entries: () => guardEntries(xlsxContextMenuEntries(axis, commands.store, t, freezeTarget()),
          () => !run?.failure && editable()) };
    },
  });
  const finishRename = (input: HTMLInputElement | null, commit: boolean) => {
    if (renameDone.current) return;
    renameDone.current = true;
    const name = input?.value ?? '';
    setRenaming(null);
    requestAnimationFrame(() => tabsRef.current?.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]')?.focus());
    if (commit) void commands.store.execute('renameSheet', { name });
  };
  useLayoutEffect(() => { if (renaming !== null) renameDone.current = false; }, [renaming]);
  const applySelectionFormat = useCallback(() => {
    const selection = selectionRef.current;
    const active = activeRef.current;
    if (!formatToken || formatTokenRef.current !== formatToken || !selection || !editable() || dragging.current ||
      applyingFormat.current !== null || selectionKey() === formatSource.current) return;
    const target = rangeTarget(active, selection);
    const owner = run;
    const revision = ++formatRevision.current;
    applyingFormat.current = revision;
    const frame = sourceRef.current?.captureCommandFrame() ?? undefined;
    const selectionRevision = navigation.current;
    void coordinator.runAfterPendingInput(() => coordinator.command({ kind: 'applyFormat',
      payload: { target, formatToken, selection: target },
    }, { frame, selectionRevision }).result).then(() => {
      if (ownerRef.current !== owner || !owner?.current || formatRevision.current !== revision) return;
      setFormatToken(null); commands.refresh();
    }).catch(report).finally(() => {
      if (applyingFormat.current === revision) applyingFormat.current = null;
    });
  }, [formatToken, run, coordinator, selectionFinished]);

  const point = (event: Pick<MouseEvent, 'clientX' | 'clientY'>) => {
    const frame = sourceRef.current?.painted;
    const canvas = canvasRef.current;
    if (!frame || frame.request.sheet !== activeRef.current || !canvas) return { cell: null, chart: null };
    const rect = canvas.getBoundingClientRect();
    const x = (event.clientX - rect.left) / frame.request.zoom;
    const y = (event.clientY - rect.top) / frame.request.zoom;
    return { cell: frame.geometry ? cellAtPoint(frame.geometry, x, y) : null,
      chart: objectAtPoint(frame.displayList, x, y) };
  };
  const fillCellAt = useCallback((clientX: number, clientY: number): CellAddr | null =>
    point({ clientX, clientY }).cell, []);
  beginTyping.current = () => {
    const selected = selectionRef.current;
    if (!run?.ready || !editable() || !selected || !typingAllowed(selected.anchor)) return false;
    reveal(activeRef.current, selected.anchor);
    return true;
  };
  const openCell = (seed?: string) => { if (beginTyping.current()) draftController.open(seed); };
  keyboardRef.current = () => draftController.tapped ? null : draftController.keyboardField;
  const sheetLabel = catalog.find((sheet) => sheet.index === active)?.name || t('a11y.gridLabel');
  const keyboard = useMemo(() => ({ label: sheetLabel, typing: typingAllowed }),
    [sheetLabel, typingAllowed, pluginHost.activations]);
  const onMouseDown = (event: MouseEvent, pressed?: ReturnType<typeof point>) => {
    if (fromPlugin(event) || !run?.ready || run.failure || draftController.cellInput?.contains(event.target as Node)) return;
    const at = pressed ?? (draftController.compositionId === undefined ? undefined : point(event));
    const sheet = activeRef.current;
    if (draftController.afterComposition(() => {
      if (activeRef.current !== sheet) return;
      onMouseDown(event, at);
      dragging.current = false; chartDrag.current = null;
    })) return;
    draftController.commit('cell'); draftController.commit('formula'); flushNudge();
    if (event.button === 2 || (event.button === 0 && event.ctrlKey && isMacPlatform())) return;
    const { cell, chart } = at ?? point(event);
    clickStart.current = null;
    if (chart) {
      selectObject(chart);
      setChartPreview(null);
      if (editable() && chart.movable && event.button === 0) chartDrag.current = {
        generation: run.generation, sheet: activeRef.current, id: chart.id, picture: chart.picture,
        zoom: sourceRef.current?.painted?.request.zoom ?? zoomRef.current,
        x: event.clientX, y: event.clientY,
      };
      focus(); event.preventDefault(); return;
    }
    setSelectedChart(null);
    const selected = selectionRef.current;
    if (!cell || event.shiftKey && !selected) return;
    const next = event.shiftKey ? extendTo(selected!, cell, limits()) : selectionAt(mergeAnchorCell(cell, merges()));
    predict(activeRef.current, next, true);
    command({ kind: 'select', payload: { selection: rangeTarget(activeRef.current, next) } });
    clickStart.current = cell; dragging.current = true; focus();
    // the press's default action would take the keyboard from the field to the sheet around it.
    if (keyboardRef.current()) event.preventDefault();
  };
  const onMouseMove = (event: MouseEvent<HTMLDivElement>) => {
    if (fromPlugin(event) || run?.failure) return;
    // a captured resize handle owns hover feedback until it is released.
    if (chartResizeActive()) return;
    const drag = chartDrag.current;
    if (drag) {
      setChartPreview({ kind: 'move', x: event.clientX - drag.x, y: event.clientY - drag.y });
      event.currentTarget.style.cursor = 'move'; return;
    }
    const { cell, chart } = point(event);
    if (dragging.current && cell && selectionRef.current) {
      const next = extendTo(selectionRef.current, cell, limits());
      predict(activeRef.current, next, true);
      command({ kind: 'select', payload: { selection: rangeTarget(activeRef.current, next) } });
      return;
    }
    const link = cell && sourceRef.current?.painted ? hyperlinkAtCell(sourceRef.current.painted.displayList, cell.row, cell.col) : null;
    event.currentTarget.style.cursor = chart?.movable && editable() ? 'move' : chart || link ? 'pointer' : 'default';
    event.currentTarget.title = chart ? '' : link?.tooltip ?? '';
  };
  const followLink = (row: number, col: number) => {
    const frame = sourceRef.current?.painted?.displayList;
    if (!frame || run?.failure) return;
    const link = hyperlinkAtCell(frame, row, col);
    if (!link) return;
    const href = safeExternalHyperlink(link);
    if (href) { window.open(href, '_blank', 'noopener,noreferrer'); return; }
    const sheets = run?.session.editState.sheets ?? run?.session.state.sheets ?? [];
    const destination = link.location ? parseHyperlinkLocation(link.location, sheets[activeRef.current]?.name ?? '') : null;
    if (!destination) return;
    const sheet = sheets.findIndex((entry) => entry.name.toLowerCase() === destination.sheetName.toLowerCase());
    if (sheet >= 0) navigate(sheet, selectionAt(destination));
  };
  const followLinkRef = useRef(followLink);
  followLinkRef.current = followLink;
  const followLinkFromMirror = useCallback((row: number, col: number) => followLinkRef.current(row, col), []);
  const onClick = (event: MouseEvent) => {
    if (fromPlugin(event) || run?.failure) return;
    const { cell } = point(event);
    const start = clickStart.current;
    clickStart.current = null;
    const frame = sourceRef.current?.painted?.displayList;
    if (!cell || !start || !frame || cell.row !== start.row || cell.col !== start.col) return;
    followLink(cell.row, cell.col);
  };
  const armedPaste = useRef<{
    key: KeyboardEvent['nativeEvent'];
    owner: typeof run;
    apply(access: ReturnType<typeof clipboardAccess>): void;
  } | null>(null);
  useLayoutEffect(() => {
    const win = scrollRef.current?.ownerDocument.defaultView;
    if (!win) return;
    const disarm = () => { armedPaste.current = null; };
    const onPaste = (event: ClipboardEvent) => {
      const paste = armedPaste.current;
      disarm();
      const grid = scrollRef.current;
      if (!paste || paste.owner !== ownerRef.current || paste.key.defaultPrevented || event.defaultPrevented || !grid) return;
      const active = (grid.getRootNode() as Document | ShadowRoot).activeElement;
      if (!grid.contains(active) || isTextField(active) || inPluginChrome(active)) return;
      event.preventDefault();
      event.stopImmediatePropagation();
      const picture = pastedPicture(event.clipboardData);
      if (picture) { paste.apply(pictureAccess(picture)); return; }
      const read = readCellPaste(event.clipboardData);
      void read.catch(() => {});
      paste.apply({ read });
    };
    win.addEventListener('pointerdown', disarm, true);
    win.addEventListener('paste', onPaste, true);
    return () => {
      disarm();
      win.removeEventListener('pointerdown', disarm, true);
      win.removeEventListener('paste', onPaste, true);
    };
  }, []);
  const onKeyDown = (event: KeyboardEvent) => {
    armedPaste.current = null;
    if (event.target === draftController.keyboardField && (draftController.fieldWaits || !draftController.getSnapshot().cell) &&
      draftController.composesKey(event)) return;
    if (fromPlugin(event) || !run?.ready || run.failure || !selectionRef.current || !viewRef.current ||
      draftController.isComposing('formula') || commands.claimsKey(event)) return;
    const mod = event.metaKey || event.ctrlKey;
    const draft = draftController.getSnapshot().cell;
    if (draft) {
      if (draftController.cellInput || draftController.key('cell', event)) return;
      if (draftController.cellKey(event)) { event.preventDefault(); return; }
      if (event.key === 'Enter') draftController.commit('cell', event.shiftKey ? 'up' : 'down');
      else if (event.key === 'Tab') draftController.commit('cell', event.shiftKey ? 'left' : 'right');
      else if (event.key === 'Escape') draftController.cancel();
      else return;
      event.preventDefault(); return;
    }
    const chart = chartRef.current;
    if (chart) {
      if (event.key === 'Escape') {
        chartDrag.current = null; nudge.current = null; setChartPreview(null); setSelectedChart(null);
        event.preventDefault(); return;
      }
      if (matchesChord('Mod+v', event, isMacPlatform())) {
        armedPaste.current = { key: event.nativeEvent, owner: ownerRef.current,
          apply: (access) => { if (access.picture) clipboardInTurn('paste', access); } };
        return;
      }
      const delta = !mod && chartKeys[event.key];
      if (delta && editable() && chart.movable) {
        const step = event.shiftKey ? 10 : 1;
        const base = nudge.current ?? { generation: run.generation, sheet: activeRef.current, id: chart.id, picture: chart.picture, dx: 0, dy: 0 };
        nudge.current = { ...base, dx: base.dx + delta[0] * step, dy: base.dy + delta[1] * step };
        setChartPreview({ kind: 'move', x: nudge.current.dx * zoomRef.current,
          y: nudge.current.dy * zoomRef.current });
        if (nudgeTimer.current !== null) clearTimeout(nudgeTimer.current);
        const owner = run;
        nudgeTimer.current = setTimeout(() => {
          if (owner.current && !owner.retiring && ownerRef.current === owner) gestures.current.flushNudge();
        }, 250); event.preventDefault();
      }
      return;
    }
    const pressed = commands.clipboardKey(event);
    if (pressed) {
      const kind = pressed === 'pastePlainText' ? 'paste' : pressed;
      if (clipboardAllowed(kind)) {
        const apply = (access: ReturnType<typeof clipboardAccess>) => clipboardInTurn(kind, access);
        if (pressed === 'paste' && matchesChord('Mod+v', event, isMacPlatform())) {
          armedPaste.current = { key: event.nativeEvent, owner: ownerRef.current, apply };
          return;
        }
        apply(pressed === 'pastePlainText' ? plainClipboardAccess() : clipboardAccess(kind));
      }
      event.preventDefault(); return;
    }
    if (event.ctrlKey && !event.metaKey && (event.key === 'PageDown' || event.key === 'PageUp')) {
      const sheetList = shownSheets(catalogRef.current, activeRef.current);
      const position = sheetList.findIndex((sheet) => sheet.index === activeRef.current);
      const next = sheetList[position + (event.key === 'PageDown' ? 1 : -1)];
      if (position >= 0 && next) navigate(next.index);
      event.preventDefault(); return;
    }
    const request = selectionDataRequest(event);
    const movement = selectionKeyReducer(selectionRef.current, event, limits(), undefined, hidden(), merges()).type === 'move';
    if (request || movement) {
      const key = { key: event.key, ctrlKey: event.ctrlKey, metaKey: event.metaKey, shiftKey: event.shiftKey, altKey: event.altKey };
      const act = () => {
        if (draftController.getSnapshot().cell) {
          if (draftController.cellKey(key)) return;
          if (key.key === 'Enter') draftController.commit('cell', key.shiftKey ? 'up' : 'down');
          else if (key.key === 'Tab') draftController.commit('cell', key.shiftKey ? 'left' : 'right');
          return;
        }
        selectionNavigation.enqueue(key, navigationOptions());
      };
      if (selectionNavigation.defer(navigationContext(), act, true)) { event.preventDefault(); return; }
      event.preventDefault();
      selectionNavigation.enqueue(event, navigationOptions());
      return;
    }
    const key = { key: event.key, shiftKey: event.shiftKey, metaKey: event.metaKey, ctrlKey: event.ctrlKey,
      altKey: event.altKey };
    const extending = key.shiftKey && key.key !== 'Tab' && key.key !== 'Enter';
    const from = (selected: Selection) => extending ? selected : selectionAt(selected.anchor);
    const act = () => {
      const selected = selectionRef.current;
      const object = chartRef.current;
      // An entry typed before the press on a picture is still written; emptying cells never is while one is selected.
      if (!selected || object && (!object.picture || type === 'clear')) return;
      if (draftController.getSnapshot().cell) {
        if (draftController.cellKey(key)) return;
        if (key.key === 'Enter') draftController.commit('cell', key.shiftKey ? 'up' : 'down');
        else if (key.key === 'Tab') draftController.commit('cell', key.shiftKey ? 'left' : 'right');
        else if (key.key === 'Escape') draftController.cancel();
        return;
      }
      const action = selectionKeyReducer(from(selected), key, limits(), undefined, hidden(), merges());
      if (action.type === 'move') {
        predict(activeRef.current, action.selection);
        reveal(activeRef.current, action.selection.focus);
        command({ kind: 'select', payload: { selection: rangeTarget(activeRef.current, action.selection) } });
      } else if (action.type === 'startEdit') openCell(action.initialInput);
      else if (action.type === 'clear') clear();
    };
    const type = selectionKeyReducer(from(selectionRef.current), key, limits(), undefined, hidden(), merges()).type;
    if (type === 'none') {
      if (key.key === 'Escape' && selectionNavigation.defer(navigationContext(), act, true)) event.preventDefault();
      return;
    }
    event.preventDefault();
    if (!selectionNavigation.defer(navigationContext(), holdSeparators(act), false)) act();
  };

  const sheets = catalog;
  const tabs = useMemo(() => shownSheets(catalog, active), [catalog, active]);
  const defaultToolbar = useMemo(() => <PeerlessDefaultToolbar />, []);
  const reviewToolbar = props.allowHostProposals && isProposalsAvailable() ? <ToolbarCommandButton id="proposalsPanel" /> : null;
  const toolbar = props.showToolbar === false ? null : props.toolbar === undefined ? props.readOnly ? reviewToolbar : defaultToolbar : props.toolbar;
  const renderDock = (placement: DockPlacement) => pluginHost.managed ? <PluginDock host={pluginHost.host}
    placement={placement} activations={pluginHost.activations.filter((activation) => activation.plugin.panel?.placement === placement)}
    available={dockArea} /> : null;
  const painted = sourceRef.current?.painted;
  return <XlsxCommandContext.Provider value={commands.store}><EditorChromeContext.Provider value={true}>
    <PeerlessChromeContext.Provider value={true}>
    <PeerlessWorkerInputs conventions={conventions} onNavigate={navigateFromNameBox} controller={draftController} presentation={presentation} run={run} active={active}
      selectedChart={selectedChart !== null} error={Boolean(error)} readOnly={Boolean(props.readOnly)} navigation={navigation}
      cellEditable={typingAllowed} gateRevision={pluginHost.activations}>
      <div dir="ltr" ref={rootRef} className={props.className} role="application" aria-label={t('editor.appLabel')}
        onPointerDownCapture={(event) => { pressedAt.current = performance.now(); acts.current++; draftController.tapped = event.pointerType === 'touch'; }}
        onKeyDownCapture={(event) => {
          pressedAt.current = performance.now();
          if (!event.repeat) acts.current++;
          if (!fromPlugin(event) && event.key === 'Escape' && !(event.target instanceof Element && event.target.closest('[role="menu"]'))) {
            cellClipboard.cancelCut(); setFormatToken(null); commands.refresh();
          }
        }}
        onKeyDown={(event) => {
          if (fromPlugin(event) || event.key !== 'F6' || event.altKey || event.ctrlKey || event.metaKey) return;
          if (event.target instanceof Element && event.target.closest('[aria-modal="true"], [role="menu"]')) return;
          if (cycleEditorRegion(event.currentTarget, scrollRef.current, event.shiftKey)) event.preventDefault();
        }}
        style={{ position: 'relative', display: 'flex', flexDirection: 'column', width: '100%', height: '100%',
          minWidth: 0, color: '#202124', background: '#ffffff', fontFamily: 'ui-sans-serif, system-ui, sans-serif', ...props.style }}>
        <PeerlessSelectionEffect store={presentation} onChange={applySelectionFormat} />
        {toolbar != null && <div data-testid="xlsx-toolbar" style={{ flex: '0 0 auto' }}>{toolbar}</div>}
        {collaborationPresence && <ConnectionEnded provider={collaborationPresence}
          readOnly={props.readOnly} t={t} reloadPage={t('editor.reloadPage')} />}
        <div ref={dockAreaRef} data-testid="xlsx-workspace" style={{ position: 'relative', display: 'flex', flex: 1, minHeight: 0 }}>
          {renderDock('left')}
          <div style={{ position: 'relative', display: 'flex', flexDirection: 'column', flex: 1, minWidth: 0, minHeight: 0 }}>
          <ReplaceDialog
            open={replaceOpen}
            target={replaceTarget}
            api={replaceApi}
            readOnly={Boolean(props.readOnly)}
            onClose={() => setReplaceOpen(false)}
            onApplied={() => commands.refresh()}
          />
          {isProposalsAvailable() && proposalsPanelOpen && <ProposalsPanel proposals={proposals} staleFor={staleFor}
            style={{ top: 4, right: 8, width: 'min(320px, calc(100% - 16px))', maxHeight: 'min(420px, calc(100% - 12px))' }} />}
          {pluginHost.rowGutter && <PluginRowGutter host={pluginHost.host} index={pluginHost.rowGutter}
            painted={pluginHost.painted} zoom={zoom} top={props.showSheetHeaders ? COLUMN_HEADER_HEIGHT : 0} />}
          <PeerlessSheetGrid store={presentation} active={active} leadingInset={pluginHost.rowGutter ? ROW_GUTTER_WIDTH * zoom : 0} showSheetHeaders={Boolean(props.showSheetHeaders)} headerHandlers={headerHandlers}
            selectAllLabel={t('commands.selectAll')}>
          <input ref={pictureInput} type="file" accept={SHEET_PICTURE_ACCEPT} aria-label={t('toolbar.insertImage')} style={{ display: 'none' }}
            onChange={({ currentTarget }) => {
              const file = currentTarget.files?.[0];
              currentTarget.value = '';
              if (file) insertPicture(file);
            }} />
          <div ref={scrollRef} id={gridId} data-testid="xlsx-scroll" tabIndex={0} onKeyDown={onKeyDown}
            role="group" aria-roledescription={t('a11y.gridRoleDescription')}
            aria-label={sheets.find((sheet) => sheet.index === active)?.name || t('a11y.gridLabel')}
            onFocus={(event) => {
              const field = keyboardRef.current();
              if (event.target === event.currentTarget && field && event.relatedTarget !== field) field.focus({ preventScroll: true });
              else if (event.target === event.currentTarget || event.target === field) announceRef.current?.();
            }}
            onBlur={() => { armedPaste.current = null; }}
            onMouseDown={(event) => onMouseDown(event)} onMouseMove={onMouseMove} onClick={onClick}
            onDoubleClick={(event) => {
              if (fromPlugin(event) || point(event).chart) return;
              const cell = point(event).cell;
              const frame = sourceRef.current?.painted?.displayList;
              if (cell && frame && hyperlinkAtCell(frame, cell.row, cell.col)) return;
              openCell();
            }}
            onMouseLeave={(event) => { event.currentTarget.style.cursor = 'default'; event.currentTarget.title = ''; }}
            style={{ position: 'relative', flex: 1, overflow: 'auto', minHeight: 0, outline: 'none',
              ...(pluginHost.rowGutter && !props.showSheetHeaders ? { marginLeft: ROW_GUTTER_WIDTH * zoom } : {}) }}>
            <PeerlessWorkerExtent store={presentation} zoom={zoom} />
            <div style={{ position: 'sticky', top: 0, left: 0, width: 0, height: 0 }}>
              <canvas ref={canvasRef} style={{ display: 'block', position: 'absolute', top: 0, left: 0 }} />
              <PeerlessWorkerOverlay store={presentation} active={active} zoom={zoom} selectedChart={selectedChart}
                chartPreview={chartPreview} chartSheetExtent={chartSheetExtent}
                onResizeStart={(handle, event) => { flushNudge(); startChartResize(handle, event); }}
                onResizeNudge={nudgeChartResize}
                controller={draftController} run={run} disabled={Boolean(error) || Boolean(props.readOnly)}
                showSheetHeaders={Boolean(props.showSheetHeaders)}
                onFill={fillSelection} cellAt={fillCellAt} fillHandle={props.fillHandle} keyboard={keyboard} />
              <PeerlessWorkerPresence store={presentation} run={run} provider={collaborationPresence}
                active={active} sheets={sheets} />
              {pluginHost.managed && <PluginOverlays host={pluginHost.host} activations={pluginHost.activations}
                layerRef={pluginHost.overlayLayerRef} width={(painted?.displayList.width ?? 0) * (painted?.request.zoom ?? zoom)}
                height={(painted?.displayList.height ?? 0) * (painted?.request.zoom ?? zoom)} />}
            </div>
          </div>
          </PeerlessSheetGrid>
          {renderDock('bottom')}
          </div>
          {renderDock('right')}
          {error && sheets.length === 0 && <WorkbookFailure
            kind={isEngineLoadError(error) ? 'load' : isSharedStateRefusal(error) ? 'join' : 'open'} details={error.message}
            onReload={isEngineLoadError(error) ? reloadPage : undefined} />}
          {!props.file && !error && <div data-testid="xlsx-empty" role="status" style={{ position: 'absolute', inset: 0,
            display: 'grid', placeItems: 'center', color: '#5f6368', pointerEvents: 'none' }}>{t('editor.openPrompt')}</div>}
          {props.file && !run?.ready && !error ? <LoadingLayer>{props.loadingIndicator}</LoadingLayer> : null}
        </div>
        <PeerlessWorkerAccessibility store={presentation} active={active} sheets={sheets} onFollowLink={followLinkFromMirror} />
        <PeerlessWorkerAnnouncer store={presentation} active={active} sheets={tabs} focusTarget={scrollRef} announceRef={announceRef} />
        {slowSave && <div role="status" dir="auto">{t('editor.slowSave')}</div>}
        {refusal && <div data-testid="xlsx-input-refusal" role="alert">
          {refusal.message ?? (refusal.cause ? t(REFUSAL_CAUSE_KEYS[refusal.cause])
            : <>{commandReason(refusal.code, { translate: t }).message}{refusal.detail ? `: ${refusal.detail}` : ''}</>)}
        </div>}
        {error && sheets.length > 0 && <StoppedWorkbook key={run?.generation} details={error.message} fileName={props.fileName}
          run={props.collaboration === undefined && run?.rescuable ? run : null} />}
        {gridMenu.element}{tabMenu.element}{headerMenu.element}
        {tabs.length > 0 && <div ref={tabsRef} data-testid="xlsx-sheet-tabs" role="tablist" aria-label={t('editor.sheetTabsLabel')}
          style={{ display: 'flex', gap: 2, padding: '4px 6px', borderTop: '1px solid #e0e0e0', background: '#fafafa', overflowX: 'auto' }}>
          {tabs.map((sheet, position) => renaming === sheet.index ? <input key={sheet.id} data-testid="xlsx-sheet-rename"
            aria-label={t('editor.renameSheetLabel')} defaultValue={sheet.name} maxLength={31} autoFocus
            onFocus={(event) => event.currentTarget.select()}
            onKeyDown={(event) => {
              if (event.key === 'F6') event.stopPropagation();
              if (event.key === 'Enter') { event.preventDefault(); finishRename(event.currentTarget, true); }
              else if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); finishRename(event.currentTarget, false); }
            }}
            onBlur={(event) => finishRename(event.currentTarget, true)}
            style={{ border: `1px solid ${BRAND}`, padding: '3px 8px', font: 'inherit', width: Math.max(80, sheet.name.length * 9) }} />
            : <button key={sheet.id} role="tab" aria-selected={sheet.index === active} disabled={Boolean(error)}
            tabIndex={sheet.index === active ? 0 : -1} aria-controls={gridId} data-sheet-index={sheet.index}
            onClick={() => navigate(sheet.index)}
            onDoubleClick={() => { if (commands.store.getState('renameSheet').enabled) void commands.store.execute('renameSheet', null); }}
            onKeyDown={(event) => {
              if (event.target !== event.currentTarget) return;
              const next = sheetTabTarget(event.key, position, tabs.length);
              if (next === null) return;
              event.preventDefault();
              navigate(tabs[next].index);
              (event.currentTarget.parentElement?.children[next] as HTMLElement | undefined)?.focus();
            }}
            style={{ border: 'none', padding: '4px 12px', cursor: 'pointer', background: sheet.index === active ? '#ffffff' : 'transparent',
              borderBottom: sheet.index === active ? `2px solid ${BRAND}` : '2px solid transparent', fontWeight: sheet.index === active ? 600 : 400 }}>
            {sheet.name}
          </button>)}
        </div>}
      </div>
    </PeerlessWorkerInputs>
    </PeerlessChromeContext.Provider>
    {props.autosave !== undefined && !props.collaboration && run && <AutosaveBridge props={props} latest={committed} run={run} saved={saved}
      bridge={{ ...bridge, draftController }} />}
  </EditorChromeContext.Provider></XlsxCommandContext.Provider>;
}

function AutosaveBridge({ props, latest, run, saved, bridge }: {
  props: PeerlessSessionWorkbookProps; latest: { readonly current: PeerlessSessionWorkbookProps };
  run: PeerlessWorkbookSession; saved: () => void; bridge: XlsxAsyncExportBridge & { draftController: WorkerDraftController };
}) {
  const postponed = useRef(false);
  useAutosave({
    autosave: props.autosave,
    blocked: props.readOnly || !props.onSave,
    onSaveState: props.onSaveState,
    save: async () => {
      const input = bridge.exportCoordinator();
      if (!run.current || run.readOnly || run.failure || !input) return null;
      if (bridge.draftController.ownsFocus) {
        postponed.current = true;
        return null;
      }
      postponed.current = false;
      const bytes = await input.save();
      const onSave = latest.current.onSave;
      if (!run.current || run.failure || !onSave) return null;
      onSave(bytes);
      saved();
      return bytes.byteLength;
    },
    subscribe: (changed) => {
      let version = run.session.confirmedBasis.version;
      const resume = () => {
        if (!postponed.current || !run.current || bridge.draftController.ownsFocus) return;
        postponed.current = false;
        changed(version);
      };
      const stopDraft = bridge.draftController.subscribe(resume);
      const stopAck = run.session.onAck(() => {
        const next = run.session.confirmedBasis.version;
        if (next === version) resume();
        else if (run.current) changed(next);
        version = next;
      });
      return () => {
        postponed.current = false;
        stopAck();
        stopDraft();
      };
    },
    version: () => run.session.confirmedBasis.version,
    opened: run.openedVersion,
  }, run);
  return null;
}

function sheetTabTarget(key: string, position: number, count: number): number | null {
  if (count === 0) return null;
  if (key === 'ArrowRight') return (position + 1) % count;
  if (key === 'ArrowLeft') return (position - 1 + count) % count;
  if (key === 'Home') return 0;
  if (key === 'End') return count - 1;
  return null;
}

/** F6 / Shift+F6 cycles focus between the toolbar, the grid and the sheet tabs, as Excel does. */
function cycleEditorRegion(root: HTMLElement, grid: HTMLElement | null, backwards: boolean): boolean {
  const toolbar = root.querySelector<HTMLElement>('[data-testid="xlsx-toolbar"]');
  const tabs = root.querySelector<HTMLElement>('[data-testid="xlsx-sheet-tabs"]');
  const focusable = toolbar ? [...toolbar.querySelectorAll<HTMLElement>('button, input, select, [tabindex]')]
    .filter((element) => element.getAttribute('tabindex') !== '-1' && !(element as HTMLButtonElement).disabled &&
      !element.closest('[inert], [aria-hidden="true"]')) : [];
  const targets = [
    focusable.find((element) => element.getAttribute('tabindex') === '0') ?? focusable[0] ?? null,
    grid,
    tabs?.querySelector<HTMLElement>('[role="tab"][aria-selected="true"]') ?? null,
  ];
  const regions = [toolbar, grid, tabs];
  const active = root.ownerDocument.activeElement;
  const current = regions.findIndex((region) => region && active && region.contains(active));
  for (let step = 1; step <= regions.length; step++) {
    const index = ((current < 0 ? (backwards ? 0 : regions.length - 1) : current) + (backwards ? -step : step) +
      regions.length * 2) % regions.length;
    const target = targets[index];
    if (!target) continue;
    target.focus();
    const reached = root.ownerDocument.activeElement;
    if (reached === target || target === grid && target.contains(reached)) return true;
  }
  return false;
}

