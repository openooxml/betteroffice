/**
 * Headless entry — the DOM-free compute surface for server rendering, tests,
 * and workers. Re-exports only pure viewport math and the display-list types;
 * no canvas, no wasm loader, no framework. The seam-purity test walks the
 * import closure from this file and fails if anything impure creeps in.
 */

export type {
  Rect,
  TextAlign,
  FillRectCmd,
  PatternFillCmd,
  PatternType,
  LineCmd,
  GeometryPathCommand,
  PathStroke,
  PathCmd,
  TextCmd,
  ImageCmd,
  ImageCrop,
  ImageTurn,
  DrawCmd,
  DisplayList,
  GridMeta,
  HyperlinkRegion,
  ChartRegion,
  ChartA11yAttrs,
  PictureRegion,
} from './display-list/types';

export type { TrackOffsets, ViewportState, VisibleRange, VisibleCells } from './viewport/index';

export {
  trackCount,
  totalExtent,
  visibleRange,
  visibleCells,
  clampScroll,
  uniformOffsets,
} from './viewport/index';

export type {
  CellAddr,
  Selection,
  CellRange,
  Direction,
  SelectionLimits,
  SelectionData,
  SelectionHidden,
  SelectionMerges,
  MoveOpts,
  KeyInput,
  SelectionAction,
} from './selection/index';

export {
  selectionAt,
  normalizeRange,
  rangeContains,
  cellCount,
  extendTo,
  moveFocus,
  selectionKeyReducer,
} from './selection/index';

export { cellAtPoint, cellRect, chartRegionAtPoint, rangeRect } from './hittest/index';

export type { HyperlinkDestination } from './hyperlinks/index';
export {
  hyperlinkAtCell,
  parseHyperlinkLocation,
  safeExternalHyperlink,
} from './hyperlinks/index';

export type { CellInput } from './clipboard/index';
export { toTsv, fromTsv } from './clipboard/index';

export type {
  A11yStrings,
  A11yCell,
  A11yChart,
  A11yColumnHeader,
  A11yRow,
  A11yGrid,
} from './a11y/index';
export { buildA11yGrid } from './a11y/index';
