import type {
  CalculationStatus, ConditionalFormatInfo, DataValidationInfo, Proposal, ProposalEdit, SaveResult, WorkbookCalculationContext, WorkbookHandle,
  XlsxDefinedNamesRequest, XlsxDefinedNamesResult, XlsxPngOptions, XlsxPngTarget, XlsxReadRequest, XlsxReadResult,
  XlsxFindRequest, XlsxFindResult, XlsxEditRequest, XlsxEditResult, XlsxFontFace, XlsxPngFont, XlsxValidationResult,
} from '@betteroffice/xlsx';
import { editorExportFaces } from '../useDefaultFonts';
import type { XlsxPointPosition } from '../XlsxEditor.types';
import { hasLoneSurrogate } from '../mediaPath';
import type { XlsxPluginDocumentAccess } from '../plugins/createPluginDocumentAccess';
import type { createPeerlessPluginDocument } from '../plugins/createPeerlessPluginDocument';
import type { XlsxAdmission } from '../plugins/createPluginClients';
import { guardAsyncEditorApi } from './guardAsyncEditorApi';
import { XlsxCommandAdmissionError, xlsxCommandController } from '../commands/createXlsxCommandStore';
import type { XlsxCommandFailureCode, XlsxCommandResult, XlsxCommandStore } from '../commands/types';
import { commandReason } from '../commands/evaluate';
import { PeerlessWorkerCommandRefusal, type PeerlessWorkerInputCoordinator } from '../commands/peerlessWorkerInputCoordinator';
import type { WorkerEditorApiBridge } from './createWorkerEditorApi';
import type { PeerlessWorkbookSession } from './usePeerlessSessionWorkbook';
import type { AsyncCollaborationReplica } from '@betteroffice/xlsx/collaboration';
import { copyWorkbookCalculationContext } from '@betteroffice/shared/office-session/workbookCalculationContext';

export interface XlsxProposalRequest {
  agentId: string;
  note?: string | null;
  edits: ProposalEdit[];
}

export type XlsxProposalResult =
  | { ok: true; proposal: Proposal }
  | Extract<XlsxCommandResult, { ok: false }>;

/**
 * Host reads, edits and saves commit pending input first. Admission rejects with
 * XlsxCommandAdmissionError for input-failed, document-replaced or editor-unavailable.
 * Session failures reject with the session error.
 * @experimental
 */
export interface XlsxAsyncEditorApi {
  readonly hydrated: boolean;
  readonly failure: Error | null;
  whenHydrated(): Promise<void>;
  recoverySave(): Promise<{ bytes: Uint8Array; recovery: true }>;
  /** Commits pending input and waits for acknowledgement. */
  flushPendingInput(): Promise<void>;
  /** Returns the painted cell at client coordinates, or null outside the grid. */
  readPositionAtPoint(clientX: number, clientY: number): Promise<XlsxPointPosition | null>;
  /** Commits pending input and clears the cell or chart selection. */
  clearSelection(): Promise<void>;
  /** Commits pending input before reading the workbook version. */
  version(): Promise<string>;
  calculationStatus(): Promise<CalculationStatus>;
  setCalculationContext(ctx: WorkbookCalculationContext | null): Promise<void>;
  recalculate(): Promise<CalculationStatus>;
  /** Reads cells after pending input commits. */
  readCells(request: XlsxReadRequest): Promise<XlsxReadResult>;
  /** Searches display text after pending input commits. */
  findText(request: XlsxFindRequest): Promise<XlsxFindResult>;
  /** Original bytes of a picture part; `undefined` when no picture draws it. */
  mediaBytes(path: string): Promise<Uint8Array | undefined>;
  readProposals(): Promise<{ ok: true; version: string; proposals: (Proposal & { stale: boolean })[] }>;
  readConditionalFormats(request: { sheetId: string }): Promise<{ ok: boolean; version: string; rules: ConditionalFormatInfo[] }>;
  /** The sheet's data validation rules, or only those on an A1 `range`, after pending input commits. */
  readDataValidations(request: { sheetId: string; range?: string }): Promise<{ ok: boolean; version: string; rules: DataValidationInfo[] }>;
  /**
   * Column widths and row heights after pending input commits: one entry per index of the
   * inclusive A1 spans (`"B:D"`, `"C"`, `"2:5"`, `"7"`), in setColumnWidth and setRowHeight
   * units, a hidden track at the size unhiding restores. An omitted span reads none; an unknown
   * sheet, an unparsable span or more than 100,000 entries reads `ok: false` with none.
   */
  readSheetLayout(request: { sheetId: string; columns?: string; rows?: string }): Promise<{
    ok: boolean;
    version: string;
    columns: { index: number; width: number; hidden: boolean }[];
    rows: { index: number; height: number; hidden: boolean }[];
  }>;
  readDefinedNames(request?: XlsxDefinedNamesRequest): Promise<XlsxDefinedNamesResult>;
  /** Refuses with `read-only` while the editor is read-only. */
  validateEdits(request: XlsxEditRequest): Promise<XlsxValidationResult>;
  /** Applies against `expectVersion` after pending input commits; notifies once if applied. */
  applyEdits(request: XlsxEditRequest): Promise<XlsxEditResult>;
  save(options: { warnings: true }): Promise<SaveResult>;
  /** Commits pending input, returns bytes and calls onSave without downloading. */
  save(): Promise<Uint8Array>;
  readonly commands: XlsxCommandStore;
  readonly collaboration: AsyncCollaborationReplica | null;
  /** Stages tracked cell edits after pending input drains. */
  proposeChanges(request: XlsxProposalRequest): Promise<XlsxProposalResult>;
  focus(): void;
  /** Draws a viewport or a cell range of a sheet as PNG bytes, after pending input. */
  renderPng(target: XlsxPngTarget, options?: XlsxPngOptions): Promise<Uint8Array>;
  exportStructured(...args: Parameters<WorkbookHandle['exportStructured']>): Promise<ReturnType<WorkbookHandle['exportStructured']>>;
  exportMarkdown(...args: Parameters<WorkbookHandle['exportMarkdown']>): Promise<ReturnType<WorkbookHandle['exportMarkdown']>>;
  printDisplayList(...args: Parameters<WorkbookHandle['printDisplayList']>): Promise<ReturnType<WorkbookHandle['printDisplayList']>>;
}

export { XlsxAsyncApiSyncAccessError } from './workerEditorErrors';

export interface XlsxAsyncExportBridge {
  editorDocument?(): ReturnType<typeof createPeerlessPluginDocument> | null;
  saved?(bytes: Uint8Array): void;
  exportCoordinator(): PeerlessWorkerInputCoordinator | null;
  /** The editor's `defaultFonts` setting, which decides the faces a PNG export forwards. */
  defaultFonts?(): boolean | undefined;
}

export function createAsyncEditorApi(
  session: PeerlessWorkbookSession,
  commands: XlsxCommandStore,
  bridge: () => WorkerEditorApiBridge & Partial<XlsxAsyncExportBridge>,
  exportFonts?: (fonts: readonly XlsxPngFont[]) => Promise<XlsxFontFace[] | undefined>,
): XlsxAsyncEditorApi {
  const assertCurrent = () => {
    if (!session.current || session.retiring) throw new XlsxCommandAdmissionError('document-replaced');
  };
  const exported = <T>(capture: () => () => Promise<T>): Promise<T> => {
    try {
      assertCurrent();
      if (session.failure) throw session.failure;
      if (!session.ready) throw new XlsxCommandAdmissionError('editor-unavailable');
      const operation = capture();
      const input = bridge().exportCoordinator?.();
      if (!input) throw new XlsxCommandAdmissionError('editor-unavailable');
      return input.runAfterPendingInput(async () => {
        assertCurrent();
        const result = await operation();
        assertCurrent();
        return result;
      }, true);
    } catch (error) { return Promise.reject(error); }
  };
  const replica = session.session.replica?.async;
  const assertProposalReady = () => {
    assertCurrent();
    if (session.failure || !session.ready) throw new XlsxCommandAdmissionError('editor-unavailable');
  };
  const proposalRefusal = (code: XlsxCommandFailureCode): XlsxProposalResult => ({
    ok: false, failure: commandReason(code, null),
  });
  const call = async <T>(operation: () => Promise<T>): Promise<T> => {
    assertCurrent();
    if (session.failure) throw session.failure;
    let result: T;
    try { result = await operation(); }
    catch (error) {
      assertCurrent();
      if (session.failure) throw session.failure;
      throw error;
    }
    assertCurrent();
    if (session.failure) throw session.failure;
    return result;
  };
  const editorDocument = () => {
    assertCurrent();
    if (session.failure) throw session.failure;
    if (!session.ready) throw new XlsxCommandAdmissionError('editor-unavailable');
    const document = bridge().editorDocument?.();
    if (!document) throw new XlsxCommandAdmissionError('editor-unavailable');
    if (document.identity() !== session) throw new XlsxCommandAdmissionError('document-replaced');
    return document;
  };
  const admittedValue = <T>(admitted: XlsxAdmission<T>): T => {
    if (admitted.ok) return admitted.value;
    throw admitted.error instanceof XlsxCommandAdmissionError
      ? admitted.error : new XlsxCommandAdmissionError(admitted.code);
  };
  const hostRead = <T>(operation: (document: XlsxPluginDocumentAccess) => Promise<T>): Promise<T> => call<T>(async () => {
    const document = editorDocument();
    return await admittedValue(await document.admit(session, () => operation(document), true));
  });
  function save(options: { warnings: true }): Promise<SaveResult>;
  function save(): Promise<Uint8Array>;
  function save(options?: { warnings: true }): Promise<Uint8Array | SaveResult> {
    return call(async () => {
      if (!session.ready) throw new XlsxCommandAdmissionError('editor-unavailable');
      const input = bridge().exportCoordinator?.();
      if (!input) throw new XlsxCommandAdmissionError('editor-unavailable');
      if (options?.warnings === true) {
        const result = await input.runAfterPendingInput(() => {
          assertCurrent();
          if (session.failure) throw session.failure;
          return session.session.saveWithWarnings();
        }, true);
        assertCurrent();
        if (session.failure) throw session.failure;
        bridge().saved?.(result.bytes);
        return result;
      }
      const bytes = await input.save();
      assertCurrent();
      if (session.failure) throw session.failure;
      bridge().saved?.(bytes);
      return bytes;
    });
  }
  const collaboration: AsyncCollaborationReplica | null = replica ? {
    clientId: replica.clientId,
    encodeStateVector: () => call(() => session.session.call.collaborationStateVector()),
    encodeStateAsUpdate: (vector) => {
      const owned = vector?.slice();
      return call(() => session.session.call.collaborationStateAsUpdate(owned));
    },
    applyUpdate: (update) => {
      const owned = update.slice();
      return call(() => replica.applyUpdate(owned));
    },
    ...replica.applyUpdateChunks && {
      applyUpdateChunks: (updates: readonly Uint8Array[]) => {
        const owned = updates.map((update) => update.slice());
        return call(() => replica.applyUpdateChunks!(owned));
      },
    },
    onUpdate(listener) {
      assertCurrent();
      return replica.onUpdate((update, origin) => {
        if (session.current && !session.retiring && !session.failure) listener(update, origin);
      });
    },
  } : null;
  const api: XlsxAsyncEditorApi = {
    get hydrated() { return session.ready; },
    get failure() { return session.failure; },
    whenHydrated: () => session.whenReady(),
    recoverySave: () => session.recoverySave(),
    flushPendingInput: () => hostRead(async () => {}),
    readPositionAtPoint: (x, y) => call(async () => bridge().getPositionAtPoint?.(x, y) ?? null),
    clearSelection: () => hostRead(async () => bridge().clearSelection()),
    version: () => hostRead(async (document) => {
      const result = await document.readVersion(session);
      if (!result.ok) throw new XlsxCommandAdmissionError('input-failed');
      return result.version;
    }),
    calculationStatus: () => hostRead(() => session.session.call.calculationStatus()),
    setCalculationContext(ctx) {
      return call(async () => {
        const captured = copyWorkbookCalculationContext(ctx);
        const document = editorDocument();
        const input = bridge().exportCoordinator?.();
        if (!input) throw new XlsxCommandAdmissionError('editor-unavailable');
        const status = await input.setCalculationContext(captured, () => {
          if (document.identity() !== session) throw new XlsxCommandAdmissionError('document-replaced');
        });
        if (typeof status.result === 'string') throw new TypeError(status.result);
      });
    },
    recalculate: () => call(async () => {
      const document = editorDocument();
      const result = admittedValue(await document.admitEdits(session, 'recalculate'));
      if ('failure' in result) {
        throw Object.assign(new Error(result.failure.message), result, { code: result.failure.code });
      }
      return result;
    }),
    readCells(request) {
      const captured = structuredClone(request);
      return hostRead(async (document) => {
        const result = await document.readCells(session, captured);
        if (!result.ok && !('version' in result)) throw new XlsxCommandAdmissionError('input-failed');
        return result;
      });
    },
    findText(request) {
      const captured = structuredClone(request);
      return hostRead(async (document) => {
        const result = await document.findText(session, captured);
        if (!result.ok && !('version' in result)) throw new XlsxCommandAdmissionError('input-failed');
        return result;
      });
    },
    mediaBytes: (path) => hostRead(async () => {
      if (hasLoneSurrogate(path)) return undefined;
      try {
        const bytes = await session.session.call.mediaBytes(path);
        return bytes === undefined ? undefined : new Uint8Array(bytes);
      } catch (error) {
        if (error instanceof Error && error.message === `no picture draws ${path}`) return undefined;
        throw error;
      }
    }),
    readProposals: () => hostRead(() => session.readProposals()),
    readConditionalFormats({ sheetId }) {
      return hostRead(() => session.session.call.readConditionalFormats({ sheetId }));
    },
    readDataValidations({ sheetId, range }) {
      return hostRead(() => session.session.call.readDataValidations({ sheetId, range }));
    },
    readSheetLayout({ sheetId, columns, rows }) {
      return hostRead(() => session.session.call.readSheetLayout({ sheetId, columns, rows }));
    },
    readDefinedNames(request) {
      const captured = structuredClone(request);
      return hostRead(() => session.session.call.listDefinedNames(captured));
    },
    validateEdits(request) {
      const captured = structuredClone(request);
      return hostRead(async (document) => {
        const result = await document.validateEdits(session, captured);
        if (!result.ok && !('version' in result)) throw new XlsxCommandAdmissionError('input-failed');
        return result;
      });
    },
    applyEdits(request) {
      const captured = structuredClone(request);
      return call(async () => {
        const document = editorDocument();
        if (!document.admitEdits) throw new XlsxCommandAdmissionError('editor-unavailable');
        return admittedValue(await document.admitEdits<never>(session, captured, () => null, (write) => write()));
      });
    },
    save,
    commands: xlsxCommandController(commands)!.guarded(assertCurrent),
    collaboration,
    async proposeChanges(request) {
      try {
        assertProposalReady();
        const captured = structuredClone(request);
        const input = bridge().exportCoordinator?.();
        if (!input) throw new XlsxCommandAdmissionError('editor-unavailable');
        return await input.runAfterPendingInput(async () => {
          assertProposalReady();
          if (input.readOnly && !bridge().allowHostProposals?.()) return proposalRefusal('read-only');
          const ticket = input.command({ kind: 'propose', payload: {
            args: [captured.agentId, captured.note ?? null, captured.edits],
          } });
          const status = await ticket.result;
          assertProposalReady();
          return { ok: true as const, proposal: status.result as Proposal };
        }, 'posted');
      } catch (error) {
        if (!session.current || session.retiring) return proposalRefusal('document-replaced');
        if (session.failure || !session.ready) return proposalRefusal('editor-unavailable');
        if (error instanceof PeerlessWorkerCommandRefusal) {
          if (error.status.reason === 'read-only') return proposalRefusal('read-only');
          if (error.status.reason === 'unsupported') return proposalRefusal('unsupported-command');
          if (error.status.reason === 'invalid-command' || error.status.reason === 'invalid-step') {
            return proposalRefusal('invalid-arguments');
          }
          return proposalRefusal('input-failed');
        }
        if (error instanceof XlsxCommandAdmissionError) return proposalRefusal(error.code);
        return proposalRefusal('command-failed');
      }
    },
    renderPng: (target, options = {}) => exported(() => {
      const { signal, onDiagnostic, ...rest } = options;
      const captured = structuredClone(target);
      const wire = structuredClone(rest);
      const defaultFonts = bridge().defaultFonts?.();
      return async () => {
        if (exportFonts) signal?.throwIfAborted();
        const call = session.session.call;
        const fonts = wire.fonts ?? (exportFonts ? await call.renderPngFonts(captured, wire).then((requests) => {
          assertCurrent();
          signal?.throwIfAborted();
          return exportFonts(requests);
        }) : await editorExportFaces(await call.renderPngFonts(captured, wire), call.decodeFontFace, defaultFonts));
        return call.renderPng(captured, { ...wire, fonts, signal, ...onDiagnostic && { onDiagnostic } });
      };
    }),
    exportStructured: (options) => exported(() => {
      const captured = structuredClone(options);
      return () => session.session.call.exportStructured(captured);
    }),
    exportMarkdown: (options, markdownOptions) => exported(() => {
      const captured = structuredClone([options, markdownOptions] as const);
      return () => session.session.call.exportMarkdown(...captured);
    }),
    printDisplayList: (...args) => exported(() => {
      const captured = structuredClone(args);
      return () => session.session.call.printDisplayList(...captured);
    }),
    focus() {
      assertCurrent();
      if (!session.failure) bridge().focus();
    },
  };
  return guardAsyncEditorApi(api);
}
