import type { FontDecoderMethods } from '@betteroffice/shared/office-session/fontDecoder';
import type { FontCdnConfiguration } from '@betteroffice/shared/office-session/fontCdn';
import type { SaveWarning } from '@betteroffice/shared/office-session/saveWarnings';
import type { XlsxDefinedNamesRequest, XlsxDefinedNamesResult } from '../definedNames';
import type { PipeOutputBatch } from '@betteroffice/shared/collaboration-pipe/protocol';
import type { MethodPolicies, SessionState } from '@betteroffice/shared/office-session';
import type { Direction, SelectionData } from '../selection/types';
import type { DisplayList, Rect } from '../display-list/types';
import type { PngPictureUnavailableDiagnostic } from '../../../../shared/office-session/pngExportError';
import type { XlsxPngFont, XlsxPngOptions, XlsxPngTarget } from '../wasm/pngTarget';

/** PNG options a session call carries; an abort signal stays on the caller's side. */
export type WorkbookPngOptions = Omit<XlsxPngOptions, 'signal' | 'onDiagnostic'>;
/** A PNG, with the pictures it leaves out if there are any. */
export type WorkbookPngReply = ArrayBuffer | { png: ArrayBuffer; diagnostic: PngPictureUnavailableDiagnostic };
import type { AwarenessPeer, CollaborationUpdateOrigin } from '../collaboration/types';
import type { XlsxExportOptions, XlsxExportResult, XlsxMarkdownContent, XlsxMarkdownOptions, XlsxStructuredContent } from '../exports';
import type {
  WorkbookCommand, WorkbookCommandContext, WorkbookCommandFrame, WorkbookCommandSelection,
  WorkbookCommandWireFrame, WorkbookEditState, WorkbookWireAck,
  WorkbookSharedCommand, WorkbookSharedWireAck, WorkbookCommandFrameRequest,
} from './commandProtocol';
import type { Checkpoint, FrameEnvelope } from '@betteroffice/shared/office-session/commands/types';
import type {
  XlsxEditRequest,
  XlsxEditResult,
  XlsxFindRequest,
  XlsxFindResult,
  XlsxReadRequest,
  XlsxReadResult,
  XlsxValidationResult,
} from '../edits';
import type {
  CalculationStatus, CapturedFormat, CellEdit, CellPoint, CellPosition, ConditionalFormatInfo, DataValidationInfo, MergedRange,
  FormatConventions, OpenWorkbookOptions, PrintMetrics, SheetInfo, Viewport,
} from '../wasm/loader';

/** @internal */
export interface WorkbookCollaborationPipeReply {
  collabPipe?: PipeOutputBatch<AwarenessPeer>[];
}

/** @experimental */
export class WorkbookPngUnavailableError extends Error {
  readonly code = 'png-unavailable';
  constructor() {
    super('PNG export is unavailable');
    this.name = 'WorkbookPngUnavailableError';
  }
}

export type WorkbookCheckpoint = Checkpoint & { encodeMs?: number };

/** @experimental Unzoomed sheet pixels. */
export type WorkbookSheetView = Pick<SheetInfo,
  'contentWidth' | 'contentHeight' | 'frozenRows' | 'frozenCols' | 'initialScrollX' | 'initialScrollY'
> & { sheet: number; version: string; frozenWidth: number; frozenHeight: number };

/** @experimental Absolute sheet rect and freeze-relative scroll position, in unzoomed pixels. */
export interface WorkbookCellGeometry {
  sheet: number;
  version: string;
  rect: Rect;
  scrollPosition: CellPosition;
}

/** @experimental Row-major editable cell text. */
export interface WorkbookCellInputs {
  sheet: number;
  version: string;
  cells: CellEdit[][];
}

/** @experimental */
export interface WorkbookFrameOptions {
  sheet?: number;
}

/** @experimental */
export interface WorkbookFrame {
  displayList: DisplayList;
  version: string;
  epoch: number;
  sequence: number;
  sheet: number;
  viewport: Viewport;
  mergedRanges?: MergedRange[];
}

/** @experimental */
export type WorkbookWireFrame = Omit<WorkbookFrame, 'displayList'> & {
  displayList: ArrayBuffer;
};

/**
 * Structured-cloneable workbook open options.
 * @experimental
 */
export interface WorkbookSessionOpenOptions extends OpenWorkbookOptions {
  wasm?: ArrayBuffer | WebAssembly.Module;
  /** @internal */
  fontCdn?: FontCdnConfiguration;
  png?: boolean;
  initialViewport?: WorkbookInitialPaintRequest;
  includeEditState?: boolean;
  initialUpdate?: Uint8Array;
  /** @internal */
  recoveryVersion?: string;
}

/** @experimental */
export interface WorkbookInitialPaintRequest {
  formatConventions?: FormatConventions;
  sheet?: number;
  width: number;
  height: number;
  zoom: number;
  dpr: number;
  requestGeneration: number;
}

/** @experimental */
export interface WorkbookInitialPaint<F = WorkbookCommandFrame> {
  sheetView: WorkbookSheetView;
  frame: F;
  editState: WorkbookEditState;
}

/** @experimental */
export type WorkbookSessionOpenReply = WorkbookSessionState & {
  pngExport?: boolean;
  clientId?: number;
  throughSeq?: number;
  revision?: number;
  historyReset?: boolean;
  initialPaint?: WorkbookInitialPaint<WorkbookCommandWireFrame>;
  editState?: WorkbookEditState;
  selection?: WorkbookCommandSelection;
};

/**
 * Sheet metadata; indices are zero-based.
 * @experimental
 */
export interface WorkbookSheetSummary {
  id: string;
  index: number;
  name: string;
  /** In a command session's edit state: the sheet is hidden or very hidden, and Excel shows no tab for it. */
  hidden?: true;
}

/**
 * Workbook projection; version counts applied batches.
 * @experimental
 */
export type WorkbookSessionState = Omit<SessionState, 'stage'> & {
  format: 'xlsx';
  stage: 'preview' | 'ready' | 'failed';
  sheets: WorkbookSheetSummary[];
  activeSheet: number;
  commandContext?: WorkbookCommandContext;
};

/**
 * Workbook change notifications after applied batches.
 * @experimental
 */
export interface WorkbookSessionEvents {
  changed: { version: number; dirty: boolean; sheets?: WorkbookSheetSummary[]; activeSheet?: number };
  collaborationUpdate: { update: Uint8Array; origin: CollaborationUpdateOrigin };
}

/**
 * Workbook RPC methods; engine version tokens remain strings.
 * @experimental
 */
export type WorkbookSessionMethods = FontDecoderMethods & {
  open(bytes: ArrayBuffer, options?: WorkbookSessionOpenOptions): WorkbookSessionOpenReply;
  /** Checkpoints are only restorable by the same engine version and codec. */
  openRecovery(checkpoint: Checkpoint, options?: Pick<WorkbookSessionOpenOptions, 'wasm' | 'png' | 'fontCdn'>): WorkbookSessionOpenReply;
  version(): string;
  collaborationStateVector(): Uint8Array;
  collaborationStateAsUpdate(remoteStateVector?: Uint8Array): Uint8Array;
  listDefinedNames(request?: XlsxDefinedNamesRequest): XlsxDefinedNamesResult;
  readConditionalFormats(request: { sheetId: string }): { ok: boolean; version: string; rules: ConditionalFormatInfo[] };
  readDataValidations(request: { sheetId: string; range?: string }): { ok: boolean; version: string; rules: DataValidationInfo[] };
  /** @internal */
  readSheetLayout(request: { sheetId: string; columns?: string; rows?: string }): {
    ok: boolean; version: string;
    columns: { index: number; width: number; hidden: boolean }[];
    rows: { index: number; height: number; hidden: boolean }[];
  };
  readCells(request: XlsxReadRequest): XlsxReadResult;
  findText(request: XlsxFindRequest): XlsxFindResult;
  validateEdits(request: XlsxEditRequest): XlsxValidationResult;
  applyEdits(request: XlsxEditRequest): XlsxEditResult;
  command(command: WorkbookCommand): WorkbookWireAck;
  edit(command: WorkbookSharedCommand): WorkbookSharedWireAck;
  /** Checkpoints are only restorable by the same engine version and codec. */
  checkpoint(preserveHistory?: boolean): WorkbookCheckpoint;
  commandFrame(request?: WorkbookCommandFrameRequest): FrameEnvelope<WorkbookCommandWireFrame> | undefined;
  frame(viewport: Viewport, options?: WorkbookFrameOptions): WorkbookWireFrame;
  sheetView(sheet: number): WorkbookSheetView;
  cellGeometry(sheet: number, row: number, col: number): WorkbookCellGeometry;
  /** With `formatConventions`, each input is the text to edit: a date as a date if typing it back gives the same value, else its serial number. */
  cellInputs(sheet: number, range: string, formatConventions?: FormatConventions): WorkbookCellInputs;
  /** @internal Formulas, without their `=`, moved between cells as a paste moves them. */
  translateFormulas(
    items: readonly { formula: string; from: CellPoint; to: CellPoint }[]
  ): ({ ok: true; formula: string } | { ok: false; error: string })[];
  selectionData(sheet: number, row: number, col: number, direction?: Direction | 'usedRange' | 'rowEnd' | 'merge'): SelectionData;
  captureFormat(sheet: number, range: string): CapturedFormat;
  sheets(): WorkbookSheetSummary[];
  calculationStatus(): CalculationStatus;
  /** The image part an `image` draw command names by `assetId`. */
  mediaBytes(assetId: string): ArrayBuffer;
  renderPng(target: XlsxPngTarget, options?: WorkbookPngOptions): WorkbookPngReply;
  /**
   * The fonts `renderPng` would paint for the same target. The editors use it to forward the faces they paint with; not public until every format has it.
   * @internal
   */
  renderPngFonts(target: XlsxPngTarget, options?: WorkbookPngOptions): XlsxPngFont[];
  exportStructured(options?: XlsxExportOptions): XlsxExportResult<XlsxStructuredContent>;
  exportMarkdown(options?: XlsxExportOptions, markdownOptions?: XlsxMarkdownOptions): XlsxExportResult<XlsxMarkdownContent>;
  printDisplayList(sheet: number, range: string, metrics: PrintMetrics, gridlines: boolean): ArrayBuffer;
  save(): ArrayBuffer;
  saveWithWarnings(): { bytes: ArrayBuffer; warnings: SaveWarning[] };
  dispose(): void;
};

export const WORKBOOK_SESSION_METHODS = {
  decodeFontFace: true,
  open: true,
  openRecovery: true,
  version: true,
  collaborationStateVector: true,
  collaborationStateAsUpdate: true,
  listDefinedNames: true,
  readConditionalFormats: true,
  readDataValidations: true,
  readSheetLayout: true,
  readCells: true,
  findText: true,
  validateEdits: true,
  applyEdits: true,
  command: true,
  edit: true,
  checkpoint: true,
  commandFrame: true,
  frame: true,
  sheetView: true,
  cellGeometry: true,
  cellInputs: true,
  translateFormulas: true,
  selectionData: true,
  captureFormat: true,
  sheets: true,
  calculationStatus: true,
  mediaBytes: true,
  renderPng: true,
  renderPngFonts: true,
  exportStructured: true,
  exportMarkdown: true,
  printDisplayList: true,
  save: true,
  saveWithWarnings: true,
  dispose: true,
} satisfies { readonly [K in keyof WorkbookSessionMethods]-?: true };

export const WORKBOOK_SESSION_POLICIES: MethodPolicies<WorkbookSessionMethods> = {
  decodeFontFace: { lane: 'interactive' },
  open: { lane: 'interactive' },
  openRecovery: { lane: 'input', reorderable: false },
  version: { lane: 'interactive' },
  collaborationStateVector: { lane: 'collab', reorderable: false },
  collaborationStateAsUpdate: { lane: 'collab', reorderable: false },
  listDefinedNames: { lane: 'interactive' },
  readConditionalFormats: { lane: 'interactive' },
  readDataValidations: { lane: 'interactive' },
  readSheetLayout: { lane: 'interactive' },
  readCells: { lane: 'interactive' },
  findText: { lane: 'interactive' },
  validateEdits: { lane: 'interactive' },
  applyEdits: { lane: 'input', mutates: true, userInput: true },
  command: { lane: 'input', userInput: true, reorderable: false },
  edit: { lane: 'input', userInput: true, mutates: true, reframes: true, reorderable: false },
  checkpoint: { lane: 'input', reorderable: false },
  commandFrame: { lane: 'input', reorderable: false },
  frame: { lane: 'interactive', reframes: true, key: 'frame', replaceableBy: 'frame' },
  sheetView: { lane: 'interactive' },
  cellGeometry: { lane: 'interactive' },
  cellInputs: { lane: 'interactive' },
  translateFormulas: { lane: 'interactive' },
  selectionData: { lane: 'interactive', reorderable: false },
  captureFormat: { lane: 'interactive', reorderable: false },
  sheets: { lane: 'interactive' },
  calculationStatus: { lane: 'interactive' },
  mediaBytes: { lane: 'interactive' },
  renderPng: { lane: 'interactive', reorderable: false },
  renderPngFonts: { lane: 'interactive', reorderable: false },
  exportStructured: { lane: 'interactive', reorderable: false },
  exportMarkdown: { lane: 'interactive', reorderable: false },
  printDisplayList: { lane: 'interactive', reorderable: false },
  save: { lane: 'interactive' },
  saveWithWarnings: { lane: 'interactive' },
  dispose: { lane: 'interactive' },
};
