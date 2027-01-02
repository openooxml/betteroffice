import type { CalculationStatus, SaveResult } from '@betteroffice/xlsx';
import { XlsxSaveRefusedError } from './XlsxSaveRefusedError';
import { inThreadExportFaces, type InThreadFonts } from './useInThreadFonts';
import type { XlsxEditorApi } from './XlsxEditor.types';
import type { XlsxAsyncEditorApi } from './worker/createAsyncEditorApi';
import { guardAsyncEditorApi } from './worker/guardAsyncEditorApi';
import { XlsxCommandAdmissionError, xlsxCommandController } from './commands/createXlsxCommandStore';
import { commandReason } from './commands/evaluate';
import { copyWorkbookCalculationContext } from '@betteroffice/shared/office-session/workbookCalculationContext';
import { hasLoneSurrogate } from './mediaPath';

export function createInThreadAsyncEditorApi(
  api: XlsxEditorApi, collaborative: boolean, assertCurrent: () => void,
  onSave: () => ((bytes: Uint8Array) => void) | undefined = () => undefined,
  defaultFonts: () => boolean | undefined = () => undefined,
  saveWithWarnings?: () => SaveResult,
  afterInput?: <T>(operation: () => T) => Promise<T>,
  recalculate?: () => Promise<CalculationStatus>,
  openedFonts: () => InThreadFonts | undefined = () => undefined,
): XlsxAsyncEditorApi {
  async function read<T>(operation: () => T): Promise<T> {
    await api.flushPendingInput();
    return operation();
  }
  const host = async <T>(operation: () => Promise<T>): Promise<T> => {
    assertCurrent();
    try {
      const value = await operation();
      assertCurrent();
      return value;
    } catch (error) { assertCurrent(); throw error; }
  };
  const handle = api.handle;
  const hostAfterInput = <T>(operation: () => T): Promise<T> => host(() => (afterInput ?? read)(() => {
    assertCurrent();
    return operation();
  }));
  async function saveAfterInput<T>(serialize: () => T, bytes: (result: T) => Uint8Array): Promise<T> {
    let result: T;
    try {
      await api.flushPendingInput();
      assertCurrent();
      try { result = serialize(); }
      catch (error) {
        if (!(error instanceof XlsxSaveRefusedError) || error.code !== 'input-pending') throw error;
        await api.flushPendingInput();
        assertCurrent();
        result = serialize();
      }
    } catch (error) {
      if (error instanceof XlsxSaveRefusedError) throw new XlsxCommandAdmissionError('input-failed');
      throw error;
    }
    assertCurrent();
    onSave()?.(bytes(result));
    return result;
  }
  function save(options: { warnings: true }): Promise<SaveResult>;
  function save(): Promise<Uint8Array>;
  function save(options?: { warnings: true }): Promise<Uint8Array | SaveResult> {
    return host<Uint8Array | SaveResult>(() => {
      if (options?.warnings === true) {
        if (!saveWithWarnings) throw new XlsxCommandAdmissionError('editor-unavailable');
        return saveAfterInput(saveWithWarnings, (result) => result.bytes);
      }
      return saveAfterInput(() => api.save(), (bytes) => bytes);
    });
  }
  return guardAsyncEditorApi({
    hydrated: true,
    failure: null,
    flushPendingInput: () => host(() => api.flushPendingInput()),
    readPositionAtPoint: (x, y) => host(async () => api.getPositionAtPoint(x, y)),
    clearSelection: () => hostAfterInput(() => api.clearSelection()),
    version: () => host(() => api.version()),
    calculationStatus: () => hostAfterInput(() => handle.calculationStatus()),
    async setCalculationContext(ctx) {
      assertCurrent();
      const captured = copyWorkbookCalculationContext(ctx);
      return hostAfterInput(() => handle.setCalculationContext(captured));
    },
    recalculate: () => host(() => {
      if (!recalculate) throw new XlsxCommandAdmissionError('editor-unavailable');
      return recalculate();
    }),
    readCells(request) {
      const captured = structuredClone(request);
      return host(() => api.readCells(captured));
    },
    findText(request) {
      const captured = structuredClone(request);
      return host(() => api.findText(captured));
    },
    mediaBytes: (path) => host(() => read(() => {
      if (hasLoneSurrogate(path)) return undefined;
      try { return handle.mediaBytes(path); }
      catch (error) {
        if (error instanceof Error && error.message === `no picture draws ${path}`) return undefined;
        throw error;
      }
    })),
    readProposals: () => hostAfterInput(() => {
      const version = handle.version();
      const proposals = handle.listProposals().map((proposal) => ({
        ...proposal, stale: handle.isProposalStale(proposal.id),
      }));
      return { ok: true as const, version, proposals };
    }),
    readConditionalFormats({ sheetId }) {
      return hostAfterInput(() => {
        const sheet = handle.sheetInfo().sheetIds.indexOf(sheetId);
        const version = handle.version();
        if (sheet < 0) return { ok: false, version, rules: [] };
        return { ok: true, version, rules: handle.conditionalFormats(sheet) };
      });
    },
    readDataValidations({ sheetId, range }) {
      return hostAfterInput(() => {
        const sheet = handle.sheetInfo().sheetIds.indexOf(sheetId);
        const version = handle.version();
        if (sheet < 0) return { ok: false, version, rules: [] };
        return { ok: true, version, rules: handle.dataValidations(sheet, range) };
      });
    },
    readSheetLayout({ sheetId, columns, rows }) {
      return hostAfterInput(() => {
        const sheet = handle.sheetInfo().sheetIds.indexOf(sheetId);
        const version = handle.version();
        const layout = sheet < 0 ? undefined : handle.sheetLayout?.(sheet, { columns, rows });
        return layout ? { ...layout, version } : { ok: false, version, columns: [], rows: [] };
      });
    },
    readDefinedNames(request) {
      const captured = structuredClone(request);
      return hostAfterInput(() => handle.listDefinedNames(captured));
    },
    validateEdits(request) {
      const captured = structuredClone(request);
      return host(() => api.validateEdits(captured));
    },
    applyEdits(request) {
      const captured = structuredClone(request);
      return host(() => api.applyEdits(captured));
    },
    proposeChanges(request) {
      const captured = structuredClone(request);
      return host(() => api.proposeChanges ? api.proposeChanges(captured) : Promise.resolve({
        ok: false as const, failure: commandReason('unsupported-command', null),
      }));
    },
    save,
    whenHydrated: api.flushPendingInput,
    recoverySave: () => read(() => ({ bytes: api.save(), recovery: true as const })),
    commands: xlsxCommandController(api.commands)!.guarded(assertCurrent),
    collaboration: collaborative ? {
      clientId: handle.clientId,
      encodeStateVector: () => read(() => handle.encodeStateVector()),
      encodeStateAsUpdate(vector) {
        const captured = vector?.slice();
        return read(() => handle.encodeStateAsUpdate(captured));
      },
      applyUpdate(update) {
        const captured = update.slice();
        return read(() => handle.applyUpdate(captured));
      },
      onUpdate: (listener) => handle.onUpdate(listener),
    } : null,
    focus: api.focus,
    async renderPng(target, options = {}) {
      const { signal, onDiagnostic, ...rest } = options;
      const captured = structuredClone(target);
      const wire = structuredClone(rest);
      const defaults = defaultFonts();
      return await read(async () => {
        const fonts = wire.fonts ?? await inThreadExportFaces(openedFonts(), handle.renderPngFonts(captured, wire), defaults, captured);
        return handle.renderPng(captured, { ...wire, fonts, signal, ...onDiagnostic && { onDiagnostic } });
      });
    },
    exportStructured(options) {
      const captured = structuredClone(options);
      return read(() => handle.exportStructured(captured));
    },
    exportMarkdown(options, markdownOptions) {
      const captured = structuredClone([options, markdownOptions] as const);
      return read(() => handle.exportMarkdown(...captured));
    },
    printDisplayList(...args) {
      const captured = structuredClone(args);
      return read(() => handle.printDisplayList(...captured));
    },
  });
}
