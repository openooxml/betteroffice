import { useLayoutEffect, useRef } from 'react';
import type { clearedCells } from '../selectionData';
import { normalizeRange, StaleProposalError } from '@betteroffice/xlsx';
import type {
  CapturedFormat,
  CellRange,
  EditResult,
  MergedRange,
  Proposal,
  Selection,
  SelectionFormatting,
  WorkbookHandle,
  XlsxSheetEntry,
} from '@betteroffice/xlsx';
import type { TFunction, Translations, TranslationKey } from '@betteroffice/xlsx-i18n';
import { isEngineTrap } from '@betteroffice/shared/office-session/trap';
import type { BorderStyle, MergeAction } from '../components/Toolbar';
import type { XlsxCommandBinding, XlsxCommandController } from './createXlsxCommandStore';
import {
  commandReason,
  DEFAULT_FONT_FAMILIES,
  DEFAULT_FONT_SIZES,
  isCellCommand,
  type XlsxCommandEnvironment,
  type XlsxSelectionEnvironment,
} from './evaluate';
import type { InputCoordinator } from './inputCoordinator';
import { engineStructuralRefusal, REFUSAL_CAUSE_KEYS } from './refusalCause';
import { isSheetProtectedError } from './workerInputErrors';
import type {
  XlsxCommandArgs,
  XlsxCommandFailureCode,
  XlsxCommandId,
  XlsxCommandResult,
} from './types';

/** What the command binding reads from the editor at the moment it is asked. */
export interface XlsxEditorView {
  sheet: number;
  selection: Selection | null;
  /** A chart or picture is selected instead of cells. */
  chartSelected: boolean;
  pictureSelected?: boolean;
  zoom: number;
  capturedFormat: CapturedFormat | null;
  borderStyle: BorderStyle | undefined;
  borderColor: string | undefined;
  proposals: readonly Proposal[];
  proposalsAvailable: boolean;
  proposalsPanelOpen: boolean;
  pngExport: boolean;
}

/** The editor operations commands are built from; every member reads live state. */
export interface XlsxEditorBridge {
  requestSave?: XlsxCommandBinding['requestSave'];
  handle(): WorkbookHandle | null;
  status(): XlsxCommandEnvironment['status'];
  readOnly(): boolean;
  allowHostProposals?(): boolean;
  collaborative(): boolean;
  /** Bumped by every committed change, so cached engine reads stay current. */
  mutation(): number;
  generation(): number;
  view(): XlsxEditorView;
  coordinator: InputCoordinator;
  i18n(): Translations | undefined;
  translate: TFunction;
  /** The font menu's families; the defaults when absent. */
  fontFamilies?: readonly string[];
  apply(result: EditResult, resetSheetView?: boolean): void;
  beginSheetRename?(): void;
  fail(error: unknown): void;
  /** Shows why the engine refused an edit, such as a write to a protected sheet. */
  refuse(code: XlsxCommandFailureCode, message?: string): void;
  setZoom(scale: number): void;
  setProposalsPanelOpen(open: boolean): void;
  setReplaceOpen?(open: boolean): void;
  setCapturedFormat(format: CapturedFormat | null, source: string | null): void;
  setBorderStyle(style: BorderStyle): void;
  setBorderColor(color: string): void;
  markStale(proposalId: string, cells: string[] | null): void;
  refreshProposals(): void;
  deliver(bytes: Uint8Array): void;
  exportPng(): Promise<void>;
  /** True once the canvas paints every committed change; false if it does not in time. */
  afterPaint(): Promise<boolean>;
  focusGrid(): void;
}

interface EngineRead {
  key: string;
  formatting: SelectionFormatting | null;
  merged: readonly MergedRange[];
  sheets: readonly XlsxSheetEntry[] | null;
  canUndo: boolean;
  canRedo: boolean;
}

/** Commands that change only the view, so they need not wait for input. */
const IMMEDIATE: ReadonlySet<XlsxCommandId> = new Set<XlsxCommandId>([
  'zoom',
  'searchMenus',
  'proposalsPanel',
]);

const UNSUPPORTED_COMMANDS = new Set<XlsxCommandId>(['cut', 'copy', 'paste', 'pastePlainText', 'clearContents', 'insertImage', 'removeImage']);
const TRACK_COMMANDS = new Set<XlsxCommandId>(['insertRows', 'deleteRows', 'insertColumns', 'deleteColumns']);
const SHEET_COMMANDS = new Set<XlsxCommandId>(['insertSheet', 'deleteSheet', 'renameSheet', 'moveSheet']);
const STRUCTURE_STEP_REFUSALS = [
  /^(?:sheet(?: index)?|row|column) \d+ (?:is )?out of range$/,
  /^sheet \d+ is not an editable worksheet$/,
  /^(?:invalid|duplicate) sheet name: /,
  /^(?:row|column) operation (?:count must be positive|exceeds sheet bounds)$/,
  /^the anchor of .+ would leave the sheet grid$/,
  /^defined name .+ has a formula above the length limit$/s,
  /^(?:chart reference exceeds the supported length|chart reference contains a character xml cannot carry)$/,
  /^sheet name contains a character xml cannot carry, and the workbook references the sheet$/,
  /^the (?:data validation|extension data validation|extension conditional format|sparkline|extension) formulas on sheet .+ cannot follow the sheet (?:rename|removal)$/s,
];

function sameSheetOrder(left: readonly string[], right: readonly string[]): boolean {
  return left.length === right.length && left.every((name, index) => name === right[index]);
}

function rangeA1(handle: WorkbookHandle, range: XlsxSelectionEnvironment): string {
  const from = handle.cell(range.sheet, range.top, range.left).a1;
  const to = handle.cell(range.sheet, range.bottom, range.right).a1;
  return `${from}:${to}`;
}

function readEngine(
  handle: WorkbookHandle,
  sheet: number,
  range: ReturnType<typeof normalizeRange>,
  key: string
): EngineRead {
  const read: EngineRead = { key, formatting: null, merged: [], sheets: null, canUndo: false, canRedo: false };
  try {
    const a1 = rangeA1(handle, { sheet, ...range, merged: [], formatting: null });
    read.formatting = handle.selectionFormatting(sheet, a1);
    read.merged = handle.mergedRanges(sheet, a1);
  } catch {}
  try {
    const history = handle.historyState();
    read.canUndo = history.canUndo;
    read.canRedo = history.canRedo;
  } catch {}
  try {
    const catalog = handle.readCells({ ranges: [] });
    if (catalog.ok) read.sheets = catalog.sheets;
  } catch {}
  return read;
}

/** Whether the sheet catalog lets users change `sheet`; protected sheets take no merges. */
export function sheetEditable(handle: WorkbookHandle, sheet: number): boolean {
  const catalog = handle.readCells({ ranges: [] });
  return !catalog.ok || catalog.sheets[sheet]?.editable !== false;
}

function mergeOps(
  sheet: number,
  selection: XlsxSelectionEnvironment,
  action: MergeAction
): unknown[] {
  const range = (top: number, left: number, bottom: number, right: number) => ({
    start: { row: top, col: left },
    end: { row: bottom, col: right },
  });
  const ops: unknown[] = [];
  if (action === 'all') {
    ops.push({
      type: 'mergeCells',
      sheet,
      range: range(selection.top, selection.left, selection.bottom, selection.right),
    });
  } else if (action === 'horizontal') {
    for (let row = selection.top; row <= selection.bottom; row++) {
      ops.push({ type: 'mergeCells', sheet, range: range(row, selection.left, row, selection.right) });
    }
  } else if (action === 'vertical') {
    for (let col = selection.left; col <= selection.right; col++) {
      ops.push({ type: 'mergeCells', sheet, range: range(selection.top, col, selection.bottom, col) });
    }
  } else {
    for (const merged of selection.merged) {
      ops.push({
        type: 'unmergeCells',
        sheet,
        range: range(merged.start.row, merged.start.col, merged.end.row, merged.end.col),
      });
    }
  }
  return ops;
}

/**
 * Binds the editor's command store to `bridge`, which the editor refreshes
 * every render; snapshots re-evaluate after every render.
 */
export function useXlsxCommandBinding(
  controller: XlsxCommandController,
  bridge: XlsxEditorBridge,
  rowsForSelection: (handle: WorkbookHandle, sheet: number, range: CellRange) => Parameters<typeof clearedCells>[2],
): void {
  const bridgeRef = useRef(bridge);
  bridgeRef.current = bridge;
  const cache = useRef<EngineRead | null>(null);

  useLayoutEffect(() => {
    const sheetHistory = new Map<number, {
      before: readonly string[];
      after: readonly string[];
      beforeActive: number;
      afterActive: number;
      resetView: boolean;
    }>();
    let historyGeneration: number | undefined;
    let admittedSheet: { id: XlsxCommandId; workbook: XlsxCommandEnvironment['workbook'] } | undefined;

    const engine = (executing: boolean): EngineRead | null => {
      const current = bridgeRef.current;
      const handle = current.handle();
      const view = current.view();
      if (!handle || current.status() !== 'ready') return null;
      const range = view.selection
        ? normalizeRange(view.selection)
        : { top: 0, left: 0, bottom: 0, right: 0 };
      const key = [
        current.generation(),
        current.mutation(),
        view.sheet,
        range.top,
        range.left,
        range.bottom,
        range.right,
      ].join(':');
      if (!executing && cache.current?.key === key) return cache.current;
      cache.current = readEngine(handle, view.sheet, range, key);
      return cache.current;
    };

    const environment = (executing: boolean, id?: XlsxCommandId): XlsxCommandEnvironment => {
      const current = bridgeRef.current;
      const view = current.view();
      const read = engine(executing);
      const sheets = read?.sheets;
      let left: number | undefined;
      let right: number | undefined;
      for (const [index, { visibility }] of (sheets ?? []).entries()) {
        if (visibility === 'hidden' || visibility === 'veryHidden' || index === view.sheet) continue;
        if (index > view.sheet) {
          right = index;
          break;
        }
        left = index;
      }
      let selection: XlsxCommandEnvironment['selection'] = null;
      if (view.chartSelected) selection = 'chart';
      else if (view.selection && read) {
        selection = {
          sheet: view.sheet,
          ...normalizeRange(view.selection),
          merged: read.merged,
          formatting: read.formatting,
        };
      }
      const workbook = sheets ? {
        sheets: sheets.map((sheet) => sheet.name), active: view.sheet,
        visibleNeighbors: { left, right }, clipboardRead: false,
      } : undefined;
      return {
        status: current.status(),
        readOnly: current.readOnly(),
        allowHostProposals: current.allowHostProposals?.(),
        collaborative: current.collaborative(),
        selection,
        canUndo: read?.canUndo ?? false,
        canRedo: read?.canRedo ?? false,
        pendingInput: current.coordinator.draft !== null,
        zoom: view.zoom,
        paintFormat: view.capturedFormat !== null,
        borderStyle: view.borderStyle ?? read?.formatting?.borderStyle ?? null,
        borderColor: view.borderColor ?? read?.formatting?.borderColor ?? null,
        pngExport: view.pngExport,
        proposals: view.proposalsAvailable
          ? view.proposals.map((proposal) => ({ id: proposal.id, label: proposal.agentId }))
          : null,
        proposalsPanelOpen: view.proposalsPanelOpen,
        fontFamilies: current.fontFamilies ?? DEFAULT_FONT_FAMILIES,
        fontSizes: DEFAULT_FONT_SIZES,
        workbook: executing && admittedSheet && admittedSheet.id === id ? admittedSheet.workbook : workbook,
        unsupportedCommands: UNSUPPORTED_COMMANDS,
        hostDisabled: sheets?.[view.sheet]?.editable === false ? TRACK_COMMANDS : undefined,
        translate: current.translate,
      };
    };

    const perform = <K extends XlsxCommandId>(
      id: K,
      args: XlsxCommandArgs[K],
      env: XlsxCommandEnvironment
    ): XlsxCommandResult | Promise<XlsxCommandResult> => {
      const current = bridgeRef.current;
      const handle = current.handle();
      const fail = (code: XlsxCommandFailureCode): XlsxCommandResult => ({
        ok: false,
        failure: commandReason(code, env),
      });
      if (!handle) return fail('editor-unavailable');
      const generation = current.generation();
      if (historyGeneration !== generation) {
        sheetHistory.clear();
        historyGeneration = generation;
      }
      const done = (changed = true): XlsxCommandResult => ({
        ok: true,
        status: changed ? 'executed' : 'noop',
      });
      const protectedSheet = (): XlsxCommandResult => {
        current.refuse('sheet-protected');
        return fail('sheet-protected');
      };
      const attempt = (work: () => XlsxCommandResult): XlsxCommandResult => {
        try {
          return work();
        } catch (error) {
          if (isSheetProtectedError(error)) return protectedSheet();
          current.fail(error);
          return fail('command-failed');
        }
      };
      const edit = (work: () => EditResult) =>
        attempt(() => {
          const result = work();
          current.apply(result);
          return done(result.applied);
        });
      /** An engine refusal that left the workbook as it was declines the edit; it is no failure. */
      const declinable = (work: () => XlsxCommandResult, step = false) => attempt(() => {
        const version = handle.version();
        try {
          return work();
        } catch (error) {
          if (!(error instanceof Error) || isEngineTrap(error) || handle.version() !== version) throw error;
          const refusal = engineStructuralRefusal(error, 'applyOps');
          if (!refusal && !step && !STRUCTURE_STEP_REFUSALS.some((pattern) => pattern.test(error.message))) throw error;
          const message = env.translate(REFUSAL_CAUSE_KEYS[refusal?.cause ?? 'other']);
          current.refuse('edit-unsupported', message);
          return { ok: false, failure: { code: 'edit-unsupported', message } };
        }
      });
      const structure = (ops: unknown[], apply = current.apply) => declinable(() => {
        const result = handle.applyOps(ops);
        if (result.applied) apply(result);
        return done(result.applied);
      });
      const bound = args as unknown as Record<string, never>;
      const selection = typeof env.selection === 'object' ? env.selection : null;
      const workbook = env.workbook;
      const activate = (result: EditResult, sheet: number): EditResult => {
        if (result.sheetInfo.activeSheet === sheet) return result;
        handle.setActiveSheet(sheet);
        return { ...result, sheetInfo: handle.sheetInfo() };
      };
      const editSheetOrder = (op: unknown, next: number, resetView: boolean) => structure([op], (result) => {
        const depth = handle.historyState().undoDepth;
        for (const step of sheetHistory.keys()) {
          if (step > depth) sheetHistory.delete(step);
        }
        sheetHistory.set(depth, {
          before: workbook!.sheets, after: result.sheetInfo.sheetNames,
          beforeActive: workbook!.active, afterActive: result.sheetInfo.activeSheet, resetView,
        });
        current.apply(activate(result, next), resetView);
      });
      const cells = () => {
        if (!selection) throw new Error('no cell selection');
        return { sheet: selection.sheet, range: rangeA1(handle, selection) };
      };
      const style = (patch: Parameters<WorkbookHandle['patchRangeStyle']>[2]) =>
        edit(() => {
          const { sheet, range } = cells();
          return handle.patchRangeStyle(sheet, range, patch);
        });
      const formatting = selection?.formatting ?? null;

      if (admittedSheet?.id === id && workbook && !sameSheetOrder(workbook.sheets, handle.sheetInfo().sheetNames)) {
        return fail('target-changed');
      }

      switch (id) {
        case 'bold':
          return style({ bold: formatting?.bold !== true });
        case 'italic':
          return style({ italic: formatting?.italic !== true });
        case 'strikethrough':
          return style({ strikethrough: formatting?.strikethrough !== true });
        case 'paintFormat':
          if (env.paintFormat) {
            current.setCapturedFormat(null, null);
            return done();
          }
          return attempt(() => {
            const { sheet, range } = cells();
            const source = `${sheet}:${selection!.top}:${selection!.left}:${selection!.bottom}:${selection!.right}`;
            current.setCapturedFormat(handle.captureFormat(sheet, range), source);
            return done();
          });
        case 'fontFamily':
          return style({ fontFamily: bound.family });
        case 'fontSize':
          return style({ fontSize: bound.points });
        case 'fontSizeStep': {
          const size = formatting?.fontSize ?? 10;
          const sizes = env.fontSizes;
          const next =
            bound.direction === 'increase'
              ? (sizes.find((entry) => entry > size) ?? size + 1)
              : ([...sizes].reverse().find((entry) => entry < size) ?? Math.max(1, size - 1));
          return style({ fontSize: next });
        }
        case 'textColor':
          return style({ textColor: bound.color });
        case 'fillColor':
          return style({ fillColor: bound.color });
        case 'numberFormat':
          return edit(() => {
            const { sheet, range } = cells();
            return bound.value === 'custom'
              ? handle.setNumberFormat(sheet, range, {
                  type: 'custom',
                  pattern: formatting?.numberFormatPattern ?? '0.00',
                })
              : handle.setNumberFormat(sheet, range, bound.value);
          });
        case 'decimalPlaces':
          return edit(() => {
            const { sheet, range } = cells();
            return handle.setNumberFormat(
              sheet,
              range,
              bound.direction === 'increase' ? 'increaseDecimal' : 'decreaseDecimal'
            );
          });
        case 'borderPreset':
          return style({
            border: {
              preset: bound.value,
              style: env.borderStyle ?? 'solid',
              color: env.borderColor ?? '#000000',
            },
          });
        case 'borderStyle':
          current.setBorderStyle(bound.value);
          return style({ border: { style: bound.value } });
        case 'borderColor':
          current.setBorderColor(bound.color);
          return style({ border: { color: bound.color } });
        case 'horizontalAlignment':
          return style({ horizontalAlignment: bound.value });
        case 'verticalAlignment':
          return style({ verticalAlignment: bound.value });
        case 'textWrapping':
          return style({ textWrapping: bound.value });
        case 'merge': {
          if (!selection) return fail('cell-selection-required');
          const ops = mergeOps(selection.sheet, selection, bound.value);
          if (ops.length === 0) return done(false);
          if (!sheetEditable(handle, selection.sheet)) return protectedSheet();
          return edit(() => handle.applyOps(ops));
        }
        case 'insertRows': case 'deleteRows': case 'insertColumns': case 'deleteColumns': {
          if (!selection) return fail('cell-selection-required');
          const rows = id === 'insertRows' || id === 'deleteRows';
          const after = bound?.position === 'below' || bound?.position === 'right';
          const start = rows ? selection.top : selection.left;
          const end = rows ? selection.bottom : selection.right;
          const type = id === 'insertRows' ? 'insertRows' : id === 'deleteRows' ? 'deleteRows'
            : id === 'insertColumns' ? 'insertCols' : 'deleteCols';
          const op = { type, sheet: selection.sheet, at: after ? end + 1 : start, count: end - start + 1 };
          if (id !== 'deleteRows') return structure([op]);
          return attempt(() => {
            const runs = rowsForSelection(handle, selection.sheet, selection);
            if (!runs) return structure([op]);
            if (!runs.length) return done(false);
            return structure(runs.reverse().map(({ start, end }) =>
              ({ ...op, at: start, count: end - start + 1 })));
          });
        }
        case 'insertSheet': {
          const { active, sheets } = workbook!;
          const prefix = env.translate('editor.sheetNamePrefix');
          const names = new Set(sheets.map((name) => name.toLowerCase()));
          let number = sheets.length + 1;
          while (names.has(`${prefix}${number}`.toLowerCase())) number += 1;
          return editSheetOrder({ type: 'addSheet', index: active, name: `${prefix}${number}` }, active, true);
        }
        case 'deleteSheet': {
          const { active, visibleNeighbors } = workbook!;
          const next = visibleNeighbors?.right ?? visibleNeighbors?.left;
          if (next === undefined) return fail('last-sheet');
          return editSheetOrder({ type: 'removeSheet', index: active }, next > active ? next - 1 : next, true);
        }
        case 'renameSheet': {
          if (args === null) {
            if (current.view().sheet !== workbook!.active) return fail('target-changed');
            current.beginSheetRename?.();
            return { ok: true, status: 'opened' };
          }
          const { active, sheets } = workbook!;
          if (bound.name === sheets[active]) return done(false);
          return structure([{ type: 'renameSheet', sheet: active, name: bound.name }]);
        }
        case 'moveSheet': {
          const { active, visibleNeighbors } = workbook!;
          const next = visibleNeighbors?.[bound.direction === 'left' ? 'left' : 'right'];
          if (next === undefined) return fail('sheet-at-edge');
          return editSheetOrder({ type: 'moveSheet', from: active, to: next }, next, false);
        }
        case 'undo':
          return declinable(() => {
            const step = sheetHistory.size ? sheetHistory.get(handle.historyState().undoDepth) : undefined;
            const result = handle.undo();
            if (result.applied && step && workbook && sameSheetOrder(workbook.sheets, step.after) &&
              sameSheetOrder(result.sheetInfo.sheetNames, step.before)) {
              current.apply(activate(result, step.beforeActive),
                workbook.sheets[workbook.active] !== step.before[step.beforeActive]);
            } else {
              current.apply(result);
            }
            return done(result.applied);
          }, true);
        case 'redo':
          return declinable(() => {
            const result = handle.redo();
            const step = result.applied && sheetHistory.size ? sheetHistory.get(handle.historyState().undoDepth) : undefined;
            if (step && workbook && sameSheetOrder(workbook.sheets, step.before) &&
              sameSheetOrder(result.sheetInfo.sheetNames, step.after)) {
              current.apply(activate(result, step.afterActive),
                step.resetView || workbook.sheets[workbook.active] !== step.after[step.afterActive]);
            } else {
              current.apply(result);
            }
            return done(result.applied);
          }, true);
        case 'save':
          try {
            current.deliver(handle.save());
            return done();
          } catch (error) {
            if (isEngineTrap(error)) {
              current.fail(error);
              return fail('command-failed');
            }
            const message = current.translate('editor.failedToSave' as string as TranslationKey);
            current.refuse('command-failed', message);
            return { ok: false, failure: { code: 'command-failed', message } };
          }
        case 'exportPng': {
          const generation = current.generation();
          let exported: Promise<void>;
          try { exported = current.exportPng(); } catch (error) { current.fail(error); return fail('command-failed'); }
          return exported.then(() => bridgeRef.current.generation() !== generation ? fail('document-replaced') : done(), (error: unknown) => {
            if (bridgeRef.current.generation() !== generation) return fail('document-replaced');
            current.fail(error);
            return fail('command-failed');
          });
        }
        case 'print': {
          const generation = current.generation();
          return current.afterPaint().then((painted) => {
            if (bridgeRef.current.generation() !== generation) return fail('document-replaced');
            if (!painted) return fail('render-failed');
            window.print();
            return done();
          });
        }
        case 'findReplace':
          current.setReplaceOpen?.(true);
          return done(false);
        case 'zoom':
          if (env.zoom === bound.scale) return done(false);
          current.setZoom(bound.scale);
          return done();
        case 'proposalsPanel': {
          const open = args === null ? !env.proposalsPanelOpen : (bound.open as boolean);
          if (open === env.proposalsPanelOpen) return done(false);
          current.setProposalsPanelOpen(open);
          return done();
        }
        case 'proposalAccept':
          try {
            current.apply(handle.acceptProposal(bound.proposalId, { force: bound.force }));
            current.markStale(bound.proposalId, null);
            current.refreshProposals();
            return done();
          } catch (error) {
            if (error instanceof StaleProposalError) {
              current.markStale(bound.proposalId, error.cells);
              current.refreshProposals();
              return fail('proposal-stale');
            }
            if (isSheetProtectedError(error)) return protectedSheet();
            current.fail(error);
            return fail('command-failed');
          }
        case 'proposalReject':
          return attempt(() => {
            const removed = handle.rejectProposal(bound.proposalId);
            current.markStale(bound.proposalId, null);
            current.refreshProposals();
            return removed ? done() : fail('proposal-not-found');
          });
        default:
          return fail('unsupported-command');
      }
    };

    const targetOf = (id: XlsxCommandId): string => {
      if (!isCellCommand(id)) return 'document';
      const view = bridgeRef.current.view();
      if (view.chartSelected) return 'chart';
      return view.selection ? `${view.sheet}:${JSON.stringify(normalizeRange(view.selection))}` : 'none';
    };

    const binding: XlsxCommandBinding = {
      requestSave: (save) => bridgeRef.current.requestSave?.(save) ?? save(),
      environment,
      ordered: (id) => {
        const current = bridgeRef.current;
        return (
          !IMMEDIATE.has(id) ||
          current.coordinator.rejected.some((entry) => entry.generation === current.generation())
        );
      },
      admit(operation, id) {
        const coordinator = bridgeRef.current.coordinator;
        if (!id || !SHEET_COMMANDS.has(id)) return coordinator.runAfterPendingInput(operation);
        const workbook = environment(false).workbook;
        return coordinator.runAfterPendingInput(() => {
          const previous = admittedSheet;
          admittedSheet = { id, workbook };
          try { return operation(); }
          finally { admittedSheet = previous; }
        });
      },
      perform,
      capture(id) {
        const current = bridgeRef.current;
        if (!current.handle()) return null;
        return { generation: current.generation(), target: targetOf(id) };
      },
      resume(origin, id) {
        const current = bridgeRef.current;
        if (!current.handle() || current.generation() !== origin.generation) {
          return 'document-replaced';
        }
        return targetOf(id) === origin.target ? null : 'target-changed';
      },
      chrome: () => ({ i18n: bridgeRef.current.i18n() }),
      focusEditor: () => bridgeRef.current.focusGrid(),
    };
    controller.attach(binding);
    return () => controller.detach(binding);
  }, [controller, rowsForSelection]);

  useLayoutEffect(() => {
    controller.refresh();
  });
}

