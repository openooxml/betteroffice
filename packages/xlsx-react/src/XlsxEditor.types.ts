import type {
  Selection, WorkbookHandle, XlsxEditRequest, XlsxEditResult, XlsxFindRequest, XlsxFindResult,
  XlsxReadRequest, XlsxReadResult, XlsxValidationResult,
} from '@betteroffice/xlsx';
import type { FontDefinition, FontLoading, FontSource } from '@betteroffice/fonts/options';
import type { RemoteFontProvider } from '@betteroffice/fonts/remote';
import type { CollaborationAwareness, CollaborationReplica } from '@betteroffice/xlsx/collaboration';
import type { Translations } from '@betteroffice/xlsx-i18n';
import type { XlsxCommandStore } from './commands/types';
import type { XlsxShortcuts } from './commands/shortcuts';
import type { ShortcutIssue } from '../../../shared/keyboard/resolve';
import type { FontFaceRequest } from '../../../shared/fontFaceRequest';
import type { XlsxEditorPluginProps } from './plugins/types';
import type { AutosaveInfo, AutosavePolicy, AutosaveState } from '../../../shared/autosave/autosave';
import { LEGACY_SYNC_API } from './runtimeOptions';
import type { XlsxProposalRequest, XlsxProposalResult, XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';
import type { XlsxWorkerEditorApi } from './worker/createWorkerEditorApi';

export interface XlsxPointPosition {
  sheet: number;
  row: number;
  col: number;
}

/**
 * The imperative surface handed to {@link XlsxEditorProps.onReady}: the open
 * workbook handle plus a `refreshProposals` to re-read the pending list after an
 * external caller (e.g. a demo agent) stages proposals on the same handle.
 *
 * The version, read and edit-batch methods run in order with the input accepted
 * before them, as commands do: cell and formula entries, chart moves, pastes and
 * cuts land first, and an IME composition ends with its text written. They reject
 * with {@link XlsxCommandAdmissionError}: `input-failed` while a refused entry
 * waits for correction or earlier input failed, `gesture-active` during a chart
 * drag, and `document-replaced` when the workbook is replaced meanwhile.
 * @deprecated Available through 0.x, planned for removal in 1.0.0. Use XlsxAsyncEditorApi.
 */
export interface XlsxEditorApi {
  flushPendingInput: () => Promise<void>;
  /** Client coordinates; sheet, row and column are zero-based. */
  getPositionAtPoint: (clientX: number, clientY: number) => XlsxPointPosition | null;
  /**
   * Closes the open cell entry and clears the selection. The entry is written
   * at once, or queued behind input still waiting to be written. An entry the
   * workbook refuses stays open, and nothing changes; one it refused earlier
   * on this sheet reopens at its own cell.
   */
  clearSelection: () => void;
  /**
   * The editor's command store, shared by its toolbar and host chrome. It
   * gates the editor's own UI; `handle` stays unrestricted host authority.
   * @experimental
   */
  readonly commands: XlsxCommandStore;
  focus: () => void;
  handle: WorkbookHandle;
  refreshProposals: () => void;
  proposeChanges?(request: XlsxProposalRequest): Promise<XlsxProposalResult>;
  /**
   * Writes the open cell entry and returns the workbook bytes at once. Throws
   * {@link XlsxSaveRefusedError} rather than return bytes without accepted
   * input: `input-pending` while earlier entries or a paste still wait to be
   * written (await `commands.execute('save', null)` instead), `input-failed`
   * while an entry the workbook refused waits for correction.
   */
  save: () => Uint8Array;
  /**
   * Scrolls the focus cell into view. Commands run after it, even in the same
   * handler, act on this selection and sheet. The open cell entry is written
   * first, or queued behind input still waiting to be written, so it may not
   * have landed when this returns. False, changing nothing, for an invalid
   * target or an open entry the workbook refuses; an entry it refused earlier
   * on `sheet` reopens at its own cell.
   */
  selectCells: (sheet: number, selection: Selection) => boolean;
  version: () => Promise<string>;
  readCells: (request: XlsxReadRequest) => Promise<XlsxReadResult>;
  findText: (request: XlsxFindRequest) => Promise<XlsxFindResult>;
  /** Refuses with `read-only` while the editor is read-only. */
  validateEdits: (request: XlsxEditRequest) => Promise<XlsxValidationResult>;
  /**
   * Applies the batch against the caller's `expectVersion` after committing pending input,
   * so input that lands first refuses it with `stale-version`. Refuses with `read-only`
   * while the editor is read-only; an applied batch calls `onChange` once.
   */
  applyEdits: (request: XlsxEditRequest) => Promise<XlsxEditResult>;
}

/** @deprecated Available through 0.x, planned for removal in 1.0.0. Use XlsxAsyncEditorApi. */
export interface XlsxWorkerViewerApi extends Omit<
  XlsxEditorApi, 'handle' | 'save' | 'selectCells' | 'version' | 'readCells' |
  'findText' | 'validateEdits' | 'applyEdits'
> {
  handle: null;
  save: () => null;
  selectCells: (sheet: number, selection: Selection) => false;
  saveAsync: () => Promise<Uint8Array | null>;
  selectCellsAsync: (sheet: number, selection: Selection) => Promise<boolean>;
  version: () => Promise<string | null>;
  readCells: (request: XlsxReadRequest) => Promise<XlsxReadResult | null>;
  findText: (request: XlsxFindRequest) => Promise<XlsxFindResult | null>;
  validateEdits: (request: XlsxEditRequest) => Promise<XlsxValidationResult | null>;
  applyEdits: (request: XlsxEditRequest) => Promise<XlsxEditResult | null>;
}

export interface XlsxEditorCollaborationOptions {
  /** Peer-unique Yrs client ID. Generated securely when omitted. */
  clientId?: number;
  /** Shared Yrs state applied before the replica is exposed. */
  initialUpdate?: Uint8Array;
  /** Receive the editor-owned collaboration replica. */
  onReplica?: (replica: CollaborationReplica | null) => void;
  /** Presence-capable provider connected to the editor-owned replica. */
  provider?: CollaborationAwareness | null;
  /**
   * Applies row, column and sheet edits, which a collaborative workbook refuses, then reopens the
   * editor on the result. A rejection's message is shown. Without it these commands are disabled.
   */
  onStructuralEdit?: (ops: readonly XlsxStructuralOp[]) => Promise<void>;
  /** The editor keeps its position here, and starts from it when one is set. */
  position?: { current: XlsxPosition | null };
}

/** A sheet, found by name or else by index, and the selection on it. */
export interface XlsxPosition { sheet: string; index: number; selection: Selection }

/** A row, column or sheet edit with zero-based positions. */
export type XlsxStructuralOp =
  | { type: 'insertRows' | 'deleteRows' | 'insertCols' | 'deleteCols'; sheet: number; at: number; count: number }
  | { type: 'addSheet'; index: number; name: string }
  | { type: 'removeSheet'; index: number }
  | { type: 'renameSheet'; sheet: number; name: string }
  | { type: 'moveSheet'; from: number; to: number };

export interface XlsxDocumentChange { version: string }

interface XlsxHostProps {
  /** BCP-47 tag for how numbers and dates are shown and typed. Defaults to en-US. */
  formatLocale?: string;
  /** Receives the version after a committed edit changes the workbook. */
  onDocumentChange?: (change: XlsxDocumentChange) => void;
  /** Whether Save also downloads a copy. Defaults to true without onSave, false with it. */
  downloadOnSave?: boolean;
  /** Initial scale, clamped to the supported zoom range. Defaults to 1. */
  initialZoom?: number;
  /** Shown while a supplied file opens. Until the editor's code has loaded it is shown in normal flow, as before. Once the editor has mounted it is shown over the grid area, in an overlay whose size does not affect the editor's layout; there it is not interactive by default: pointer input passes through it to the grid, and a control inside it that re-enables pointer input takes that input instead of the grid. */
  loadingIndicator?: React.ReactNode;
  /** Inline style overrides for the editor root. */
  style?: React.CSSProperties;
}

/** Props for XlsxEditor. */
export interface XlsxInThreadEditorProps extends XlsxEditorPluginProps, XlsxHostProps {
  /** Load bundled workbook fonts. Defaults to true. @deprecated Planned for removal in 1.0.0. Use fontSource. */
  defaultFonts?: boolean;
  /**
   * Where fonts with no bundled metric-compatible face are fetched from. Defaults to the page-wide
   * value from `configureFontCdn`, or `'bunny'` when unset. Use `'off'` to disable these requests.
   * @deprecated Planned for removal in 1.0.0. Use fontSource.
   */
  remoteFonts?: RemoteFontProvider;
  /**
   * Called when a cell needs a face the editor does not have. The bytes are used for that family,
   * before bundled or remote faces; null falls back to them. Not called when `defaultFonts`
   * is false; changing the function does not reopen, nor ask again for a face already
   * answered. Faces are registered by family for the whole page, so editors on one page must
   * serve the same bytes for a family.
   * @deprecated Planned for removal in 1.0.0. Use fonts or a fontSource provider.
   */
  loadFontFace?: (request: FontFaceRequest) => Promise<ArrayBuffer | null>;
  /** The font menu's families; absent, the menu lists the default families. */
  fontFamilies?: readonly string[];
  /** @deprecated False selects the in-thread engine. */
  experimentalWorkerOpen?: false;
  onError?: (error: Error) => void;
  /** Raw .xlsx bytes to open. When omitted the shell paints a demo frame. */
  file?: Uint8Array | ArrayBuffer;
  /** Download name for the save button; falls back to `workbook.xlsx`. */
  fileName?: string;
  /** Receives saved workbook bytes. */
  onSave?: (bytes: Uint8Array) => void;
  /** Return true for built-in saving; false or void handles/cancels the request. */
  onSaveRequest?: () => boolean | void | Promise<boolean | void>;
  /** Called after a user edit changes the workbook. */
  onChange?: () => void;
  /** Open a network-ready Yrs replica and repaint when peer updates arrive. */
  collaboration?: XlsxEditorCollaborationOptions;
  i18n?: Translations;
  /**
   * Called once an opened workbook's first frame is painted, with a handle to stage agent proposals and a
   * way to refresh the panel afterward. Enables demo/host agents without
   * exposing the wasm object through the render tree. A returned cleanup runs
   * before the workbook is replaced or disposed.
   */
  onReady?: (api: XlsxEditorApi) => void | (() => void);
  className?: string;
  /** Blocks user edits; navigation and selection remain available. */
  readOnly?: boolean;
  /** Whether to show the column and row header bands. Defaults to false. */
  showSheetHeaders?: boolean;
  /** Shows the fill handle on the selection corner. */
  fillHandle?: boolean;
  allowHostProposals?: boolean;
  /**
   * Replaces the default toolbar: omitted keeps it (hidden when read-only),
   * `null` removes it, and supplied chrome renders instead, also when
   * read-only. Compose it from `EditorToolbar mode="commands"` parts.
   * @experimental
   */
  toolbar?: React.ReactNode;
  /** `false` hides the toolbar region, whatever `toolbar` is. */
  showToolbar?: boolean;
  /**
   * Remaps or disables keyboard shortcuts; menus and tooltips follow.
   * @experimental
   */
  shortcuts?: XlsxShortcuts;
  /**
   * Reports each entry of `shortcuts` that was refused, and each default a host chord displaced.
   * Without it, refusals are logged in development builds.
   * @experimental
   */
  onShortcutIssue?: (issue: ShortcutIssue) => void;
}

/** @deprecated Available through 0.x, planned for removal in 1.0.0. Use XlsxAsyncEditorProps. */
export type XlsxWorkerViewerProps = Omit<XlsxInThreadEditorProps, 'onReady' | 'readOnly' | 'collaboration' | 'experimentalWorkerOpen' | keyof XlsxHostProps> & {
  /** @deprecated Available through 0.x, planned for removal in 1.0.0. Omit for the async editor. */
  [LEGACY_SYNC_API]: true;
  readOnly: true;
  collaboration?: undefined;
  /** Opens in the worker; without it the legacy runtime runs in-thread. */
  experimentalWorkerOpen: true;
  onReady?: (api: XlsxWorkerViewerApi) => void | (() => void);
};

/** @deprecated Available through 0.x, planned for removal in 1.0.0. Use XlsxAsyncEditorProps. */
export type XlsxWorkerEditorProps = Omit<XlsxWorkerViewerProps, 'onReady' | 'readOnly'> & {
  readOnly?: false;
  onReady?: (api: XlsxWorkerEditorApi) => void | (() => void);
};

type XlsxFontProps = {
  fontSource?: FontSource;
  fontLoading?: FontLoading;
  fonts?: readonly FontDefinition[];
};

export type XlsxAsyncEditorProps = Omit<XlsxInThreadEditorProps, 'onReady' | 'experimentalWorkerOpen'> & XlsxFontProps & {
  /**
   * Saves the workbook after the host's quiet period, through the editor's own
   * `save()`: `onSave` receives the bytes and nothing is downloaded, and
   * `onSaveRequest` does not run. Omitted, the editor behaves as before; `true`
   * takes the defaults and an object chooses them. `false` pauses: changes stay
   * dirty and are saved once it is truthy again. Unmounting drops unsaved
   * changes; call `save()` first to keep them. Autosave runs on the default
   * worker editor only, never saves while read-only or without `onSave`, and
   * stays off during collaboration. The library stores no preference and
   * renders no chrome: host chrome reads `onSaveState`.
   */
  autosave?: boolean | AutosavePolicy;
  /** Receives every autosave transition, for host chrome such as a status chip. */
  onSaveState?: (state: AutosaveState, info: AutosaveInfo) => void;
  /** @deprecated Available through 0.x, planned for removal in 1.0.0. Omit for the async editor. */
  [LEGACY_SYNC_API]?: false;
  /** @deprecated False selects the in-thread engine. */
  experimentalWorkerOpen?: boolean;
  onReady?: (api: XlsxAsyncEditorApi) => void | (() => void);
};

/** @deprecated Available through 0.x, planned for removal in 1.0.0. Use XlsxAsyncEditorProps. */
export type XlsxLegacyEditorProps = Omit<XlsxInThreadEditorProps, keyof XlsxHostProps> & {
  /** @deprecated Available through 0.x, planned for removal in 1.0.0. Omit for the async editor. */
  [LEGACY_SYNC_API]: true;
};

export type WorkerSessionProps = Omit<XlsxWorkerEditorProps, 'readOnly' | 'onReady'> & {
  readOnly?: boolean;
  onReady?: (api: XlsxWorkerEditorApi | XlsxWorkerViewerApi) => void | (() => void);
};
export type GeneralEditorSessionProps = Omit<XlsxLegacyEditorProps, 'experimentalWorkerOpen' | 'onReady'> & {
  experimentalWorkerOpen?: boolean;
  onReady?: (api: XlsxEditorApi | XlsxWorkerEditorApi | XlsxWorkerViewerApi) => void | (() => void);
};

export type XlsxEditorProps = XlsxAsyncEditorProps | (GeneralEditorSessionProps & Partial<Record<keyof XlsxFontProps, never>>);
