import { memo, useCallback, useEffect, useMemo, useSyncExternalStore } from 'react';
import type { CSSProperties, PointerEvent as ReactPointerEvent, ReactNode } from 'react';
import { buildA11yGrid, cellRect, normalizeRange, rangeRect } from '@betteroffice/xlsx';
import type { CellAddr, CellRange, PictureRegion, WorkbookSheetSummary } from '@betteroffice/xlsx';
import type { CollaborationAwareness } from '@betteroffice/xlsx/collaboration';
import { useTranslation } from '../i18n';
import { coversWholeTrack, deriveLimits, expandRangeToMergedCells, scaledRect } from '../viewer/sessionGeometry';
import { FillHandle, fillHandleAnchor } from '../components/FillHandle';
import { PeerlessWorkerCellInput, usePeerlessReadOnly, type KeyboardFieldOptions } from './PeerlessWorkerInputs';
import { cellEditorColors } from '../viewer/cellEditorColors';
import { paintedText } from '../viewer/cellReadingOrder';
import { chartResizeRect, type ChartDragPreview, type ChartResizeHandle,
  type SelectedChart } from './chartResize';
import { ChartResizeHandles } from './ChartResizeHandles';
import { selectedRegion, sheetAround } from './sheetObjects';
import type { PeerlessWorkbookSession } from './usePeerlessSessionWorkbook';
import type { WorkerDraftController } from './WorkerDraftController';
import { WorkerPresentationStore, useWorkerPresentation } from './WorkerPresentationStore';
import { PresenceStrip, RemoteSelections } from '../presence/Presence';
import { ACTIVE_CELL_WIDTH, marqueeBox, marqueeFills, MARQUEE_COLOR, MARQUEE_WIDTH, SELECTION_FILL } from '../selectionOutline';
import { usePeerlessPresence } from './usePeerlessPresence';
import { A11yGridTable } from '../components/A11yGridCell';
import { SheetGrid } from '../components/SheetGrid';
import type { SheetGridHeaderHandlers } from '../components/SheetGrid';

const selectSelection = (state: ReturnType<WorkerPresentationStore['getSnapshot']>) => state.selection;
const selectPainted = (state: ReturnType<WorkerPresentationStore['getSnapshot']>) => state.painted;
const selectView = (state: ReturnType<WorkerPresentationStore['getSnapshot']>) => state.view;
const hidden: CSSProperties = {
  position: 'absolute', width: 1, height: 1, margin: -1, padding: 0, border: 0,
  overflow: 'hidden', clip: 'rect(0 0 0 0)', whiteSpace: 'nowrap',
};

/**
 * The peerless paint lives in the presentation store, not in this shell's
 * state. Subscribe here so the header bands advance with the same painted
 * frame the canvas is showing instead of freezing at the first paint.
 */
export const PeerlessSheetGrid = memo(function PeerlessSheetGrid({ store, active, leadingInset = 0, headerHandlers, selectAllLabel, showSheetHeaders = false, children }: {
  store: WorkerPresentationStore; active: number; leadingInset?: number;
  showSheetHeaders?: boolean;
  headerHandlers?: SheetGridHeaderHandlers;
  selectAllLabel?: string; children: ReactNode;
}) {
  const painted = useWorkerPresentation(store, selectPainted);
  // the headers follow the same gated sheet as the paint: a stale selection from
  // the sheet just left must not light tracks on the one now shown.
  const selection = useWorkerPresentation(store, selectSelection);
  const paintedSheet = painted?.request.sheet === active ? active : null;
  return <SheetGrid frame={painted?.request.sheet === active ? painted.displayList : null}
    zoom={painted?.request.zoom ?? 1} leadingInset={leadingInset} showSheetHeaders={showSheetHeaders} headerHandlers={headerHandlers}
    sheet={paintedSheet}
    selectAllLabel={selectAllLabel}
    selection={painted?.request.sheet === active ? selection : null}>{children}</SheetGrid>;
});
export const PeerlessWorkerExtent = memo(function PeerlessWorkerExtent({ store, zoom }: {
  store: WorkerPresentationStore; zoom: number;
}) {
  const view = useWorkerPresentation(store, selectView);
  return <div style={{ position: 'absolute', top: 0, left: 0,
    width: view ? view.contentWidth * zoom : '100%', height: view ? view.contentHeight * zoom : '100%' }} />;
});

export const PeerlessWorkerOverlay = memo(function PeerlessWorkerOverlay({ store, active, zoom, selectedChart,
  chartPreview, chartSheetExtent, onResizeStart, onResizeNudge, controller, disabled, run,
  showSheetHeaders = false, onFill, cellAt, fillHandle, keyboard }: {
  store: WorkerPresentationStore;
  active: number;
  zoom: number;
  selectedChart: SelectedChart | null;
  chartPreview: ChartDragPreview | null;
  /** worksheet extent in content pixels, used to clamp the resize preview. */
  chartSheetExtent: { width: number; height: number } | null;
  onResizeStart: (handle: ChartResizeHandle, event: ReactPointerEvent<HTMLElement>) => void;
  onResizeNudge: (handle: ChartResizeHandle, dx: number, dy: number) => void;
  controller: WorkerDraftController;
  disabled: boolean;
  run: PeerlessWorkbookSession | null;
  showSheetHeaders?: boolean;
  onFill?(source: CellRange, destination: CellRange): void;
  cellAt?(clientX: number, clientY: number): CellAddr | null;
  fillHandle?: boolean;
  keyboard?: KeyboardFieldOptions;
}) {
  const unavailable = usePeerlessReadOnly(run, disabled);
  const { t } = useTranslation();
  const draftState = useSyncExternalStore(controller.subscribe, controller.getSnapshot);
  const drafting = draftState.cell !== null || draftState.formula !== null;
  const painted = useWorkerPresentation(store, selectPainted);
  const selection = useWorkerPresentation(store, selectSelection);
  const view = useWorkerPresentation(store, selectView);
  const scale = painted?.request.zoom ?? zoom;
  const visible = painted?.request.sheet === active ? selection : null;
  const grid = painted?.displayList.grid;
  const expanded = visible ? expandRangeToMergedCells(normalizeRange(visible), painted?.mergedRanges ?? [], showSheetHeaders) : null;
  const selectionRect = grid && expanded ? rangeRect(grid, expanded) : null;
  const selectionBottomRight = grid && expanded ? cellRect(grid, expanded.bottom, expanded.right) : null;
  const fillHandleRect = fillHandleAnchor(
    selectionRect ? scaledRect(selectionRect, scale) : null,
    selectionBottomRight ? scaledRect(selectionBottomRight, scale) : null
  );
  const focused = visible ? expandRangeToMergedCells({ top: visible.anchor.row, left: visible.anchor.col,
    bottom: visible.anchor.row, right: visible.anchor.col }, painted?.mergedRanges ?? []) : null;
  const focusRect = grid && focused ? rangeRect(grid, focused) : null;
  const fillRect = (range: CellRange) => {
    const bounds = grid ? rangeRect(grid, range) : null;
    return bounds ? scaledRect(bounds, scale) : null;
  };
  const chartRegion = selectedRegion(painted?.displayList, selectedChart);
  const chartSpace = chartRegion && painted && view ? sheetAround(chartRegion, painted, view, chartSheetExtent) : undefined;
  const shownChart = chartRegion && chartPreview?.kind === 'resize'
    ? chartResizeRect(chartRegion.rect, chartPreview.handle, chartPreview.dx, chartPreview.dy, chartSpace)
    : chartRegion?.rect ?? null;
  const showHandles = shownChart && selectedChart?.movable && selectedChart.resizable && !selectedChart.placeholder &&
    !unavailable && chartPreview?.kind !== 'move';
  const scaledChart = shownChart ? scaledRect(shownChart, scale) : null;
  const rect = useCallback((row: number, col: number, sheet: number) =>
    painted?.geometry && painted.request.sheet === sheet ? cellRect(painted.geometry, row, col) : null, [painted]);
  const colors = useCallback((sheet: number, bounds: { x: number; y: number; w: number; h: number }) =>
    cellEditorColors(painted?.request.sheet === sheet ? painted.displayList : null, bounds), [painted]);
  const text = useCallback((sheet: number, bounds: { x: number; y: number; w: number; h: number }) =>
    paintedText(painted?.request.sheet === sheet ? painted.displayList : null, bounds), [painted]);
  const outline = (bounds: NonNullable<typeof selectionRect>, border: string, background?: string): CSSProperties => {
    const scaled = scaledRect(bounds, scale);
    return { position: 'absolute', left: scaled.x, top: scaled.y, width: scaled.w, height: scaled.h,
      boxSizing: 'border-box', border, background };
  };
  // With headers the chart box keeps an outline: it is a movable frame rather
  // than a cell edge and has no snapped interior to straddle.
  const edgeOutline = (bounds: NonNullable<typeof selectionRect>, color: string, width: 1 | 2 = 2): CSSProperties => {
    const scaled = scaledRect(bounds, scale);
    return { position: 'absolute', left: scaled.x, top: scaled.y, width: scaled.w, height: scaled.h,
      outline: `${width}px solid ${color}`, outlineOffset: -width / 2 };
  };
  // Cell selections ride the same snapped pixel grid as the canvas gridlines:
  // the range ring is one pixel on the snapped rect and the active-cell ring is
  // two pixels straddling its boundaries, never an outline that rasterizes
  // asymmetrically at a fractional zoom.
  const marquee = (bounds: NonNullable<typeof selectionRect>, width = MARQUEE_WIDTH): CSSProperties => {
    const box = marqueeBox(scaledRect(bounds, scale), width);
    return { position: 'absolute', left: box.left, top: box.top, width: box.width, height: box.height,
      boxShadow: `inset 0 0 0 ${width}px ${MARQUEE_COLOR}` };
  };
  const fills = showSheetHeaders && selectionRect && !selectedChart
    ? marqueeFills(scaledRect(selectionRect, scale), focusRect ? scaledRect(focusRect, scale) : null) : [];
  return <div data-testid="xlsx-overlay-host"
    style={{ position: 'absolute', top: 0, left: 0, width: 0, height: 0, pointerEvents: 'none' }}>
    {fills.map((fill, index) => <div key={index} data-testid="xlsx-selection-fill"
      style={{ position: 'absolute', left: fill.x, top: fill.y, width: fill.w, height: fill.h,
        background: SELECTION_FILL }} />)}
    {selectionRect && !selectedChart && <div data-testid="xlsx-selection"
      style={showSheetHeaders ? marquee(selectionRect) : outline(selectionRect, '1px solid #217346', 'rgba(33, 115, 70, 0.12)')} />}
    {fillHandle && !unavailable && !selectedChart && !drafting && fillHandleRect && expanded && onFill && cellAt &&
      !coversWholeTrack(expanded, deriveLimits(painted?.displayList ?? null, 0)) && (
      <FillHandle rect={fillHandleRect} source={expanded}
        rectForRange={fillRect} cellAt={cellAt} onFill={onFill}
        ariaLabel={t('a11y.fillHandleLabel')} />
    )}
    {focusRect && !selectedChart && <div data-testid={showSheetHeaders ? 'xlsx-active-cell' : 'xlsx-focus'}
      style={showSheetHeaders ? marquee(focusRect, ACTIVE_CELL_WIDTH) : outline(focusRect, '2px solid #217346')} />}
    {shownChart && <div data-testid={selectedChart?.picture ? 'xlsx-picture-selection' : 'xlsx-chart-selection'} data-chart-id={selectedChart?.id} aria-hidden
      style={{ ...(showSheetHeaders ? edgeOutline(shownChart, '#217346') : outline(shownChart, '2px solid #217346')),
        ...(chartPreview?.kind === 'move' ? { transform: `translate(${chartPreview.x}px, ${chartPreview.y}px)` } : {}) }} />}
    {showHandles && scaledChart && <ChartResizeHandles rect={scaledChart} picture={selectedChart?.picture}
      onStart={onResizeStart} onNudge={onResizeNudge} />}
    <PeerlessWorkerCellInput controller={controller} zoom={scale} disabled={unavailable} rect={rect} colors={colors} text={text}
      keyboard={keyboard} selected={visible && !selectedChart ? { ...visible.anchor, sheet: active } : null} />
  </div>;
});

export const PeerlessWorkerAccessibility = memo(function PeerlessWorkerAccessibility({ store, active, sheets, onFollowLink }: {
  store: WorkerPresentationStore; active: number; sheets: WorkbookSheetSummary[];
  onFollowLink?: (row: number, col: number) => void;
}) {
  const { t } = useTranslation();
  const painted = useWorkerPresentation(store, selectPainted);
  const selection = useWorkerPresentation(store, selectSelection);
  const frame = painted?.displayList;
  const visible = painted?.request.sheet === active ? selection : null;
  const sheetName = painted ? sheets[painted.request.sheet]?.name ?? '' : '';
  const grid = useMemo(() => frame ? buildA11yGrid(frame, visible, sheetName, {
    gridLabel: t('a11y.gridLabel'), rowHeaderLabel: t('a11y.rowHeaderLabel'), columnHeaderLabel: t('a11y.columnHeaderLabel'),
    cellLabel: t('a11y.cellLabel'), cellLabelSelected: t('a11y.cellLabelSelected'), emptyCellLabel: t('a11y.emptyCellLabel'),
    emptyCellLabelSelected: t('a11y.emptyCellLabelSelected'),
  }) : null, [frame, visible, sheetName, t]);
  if (!grid) return null;
  return <PeerlessAccessibilityGrid grid={grid} pictures={frame?.pictures} onFollowLink={onFollowLink} />;
});

const PeerlessAccessibilityGrid = memo(function PeerlessAccessibilityGrid({ grid, pictures, onFollowLink }: {
  grid: ReturnType<typeof buildA11yGrid>; pictures?: readonly PictureRegion[]; onFollowLink?: (row: number, col: number) => void;
}) {
  const { t } = useTranslation();
  return <>
    <A11yGridTable grid={grid} style={hidden} onFollowLink={onFollowLink} />
    {grid.charts.map((chart, index) => <div key={`${index}:${chart.label}`} style={hidden} role="img" aria-label={chart.label} />)}
    {pictures?.map((picture) => <div key={picture.id} style={hidden} role="img" aria-label={picture.label || t('a11y.picture')} />)}
  </>;
});

export function PeerlessSelectionEffect({ store, onChange }: { store: WorkerPresentationStore; onChange(): void }) {
  const selection = useWorkerPresentation(store, selectSelection);
  useEffect(onChange, [selection, onChange]);
  return null;
}

export function PeerlessWorkerPresence({ store, run, provider, active, sheets }: {
  store: WorkerPresentationStore; run: PeerlessWorkbookSession | null;
  provider: CollaborationAwareness | null | undefined; active: number; sheets: WorkbookSheetSummary[];
}) {
  const painted = useWorkerPresentation(store, selectPainted);
  const selection = useWorkerPresentation(store, selectSelection);
  const peers = usePeerlessPresence(run, provider, active, selection, sheets);
  const sheetIds = sheets.map((sheet) => sheet.id);
  return <>
    <div style={{ position: 'absolute', top: 8, left: 0, width: painted?.request.width ?? 0,
      display: 'flex', justifyContent: 'flex-end', pointerEvents: 'none' }}>
      <PresenceStrip peers={peers} sheetIds={sheetIds} sheetNames={sheets.map((sheet) => sheet.name)} activeSheet={active} />
    </div>
    {painted?.request.sheet === active && <div style={{ pointerEvents: 'none' }}>
      <RemoteSelections peers={peers} sheetIds={sheetIds} activeSheet={active}
        grid={painted.displayList.grid} zoom={painted.request.zoom} mergedRanges={painted.mergedRanges ?? []} />
    </div>}
  </>;
}
