import type { PipeCommandPayload } from '@betteroffice/shared/collaboration-pipe/protocol';
import type { AwarenessCursor } from '../collaboration/types';
import { DEFAULT_MAX_FRAME_BYTES, XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from '../collaboration/validation';
import { SessionFailure } from '@betteroffice/shared/office-session/types';
import { localNowSerial } from './calculationClock';
import { pasteInput, pastesMergedCell, prepareRangePaste } from '@betteroffice/shared/office-session/xlsxClipboard';
import { isWorkbookCalculationContextCommand } from '@betteroffice/shared/office-session/workbookCalculationContext';
import type { XlsxEditRequest, XlsxEditResult, XlsxEditStep, XlsxRangeAddress, XlsxRangeTarget, XlsxValidationResult } from '../edits';
import { StaleProposalError, type CapturedFormat, type CellPoint, type SheetInfo, type WorkbookCalculationContext, type WorkbookHandle } from '../wasm/loader';
import {
  isRuleOrNameEdit, validateWorkbookCommandEnvelope, validateWorkbookCommandPayload, WorkbookCommandRefusal,
  type CommandBasis, type CommandIdentity, type CommandStatus, type WorkbookCommand,
  type WorkbookCommandSelection, type WorkbookEditState, type WorkbookFormatTokenResult, type WorkbookWireAck,
} from './commandProtocol';
import { resolveWorkbookToolbar } from './commandToolbar';
import { applyWorkbookReplayOp, findStructureEdit, hasLayoutEdit, workbookReplayRefused, type WorkbookReplayMethod, type WorkbookReplayOp } from './replay';
import { isEngineTrap } from '@betteroffice/shared/office-session/trap';

const STATUS_CACHE_SIZE = 256;
const FORMAT_TOKEN_CACHE_SIZE = 64;
const MAX_VALIDATION_STEPS = 128;
export const workbookAdmissionBudget = { cells: 100_000 };
const MAX_VALIDATION_TEXT = 1_048_576;
const MAX_VALIDATION_BYTES = 16 * 1024 * 1024;

function editSheetId(step: XlsxEditStep | undefined): string | undefined {
  if (!step || typeof step !== 'object') return undefined;
  if (step.op === 'setDefinedName' || step.op === 'deleteDefinedName') return step.scope ?? undefined;
  if (step.op === 'removeConditionalFormat') return step.sheetId;
  return 'target' in step ? step.target?.sheetId : undefined;
}

function hasRangeSource(step: XlsxEditStep | undefined): step is Extract<XlsxEditStep, { source: XlsxRangeTarget }> {
  return step?.op === 'applyFormat' || step?.op === 'fillRange' || step?.op === 'moveRange' || step?.op === 'copyRange';
}

function editSource(step: XlsxEditStep | undefined) {
  if (hasRangeSource(step)) return step.source;
  return step?.op === 'setCellInputs' || step?.op === 'setFormulas' ? step.copyFrom : undefined;
}

export function hasEngineBatchEdit(steps: unknown): boolean {
  return Array.isArray(steps) && Array.prototype.some.call(steps, (step) => {
    if (!step || typeof step !== 'object') return false;
    const prototype = Object.getPrototypeOf(step);
    return (prototype === null || prototype === Object.prototype) &&
      (hasRangeSource(step) || step.copyFrom !== undefined || isRuleOrNameEdit(step));
  });
}

export function translateWorkbookSheetIds<T>(value: T, from: string[], to: string[], strict?: boolean): T;
export function translateWorkbookSheetIds<T extends XlsxEditResult | XlsxValidationResult>(
  value: XlsxEditRequest, from: string[], to: string[], read: (request: XlsxEditRequest) => T,
): T;
export function translateWorkbookSheetIds(
  value: unknown, from: string[], to: string[],
  strict: boolean | ((request: XlsxEditRequest) => XlsxEditResult | XlsxValidationResult) = false,
): unknown {
  if (typeof strict === 'function') {
    const request = value as XlsxEditRequest;
    const translateId = (id: string, reserved?: string) => {
      const engineId = to[from.indexOf(id)];
      if (engineId !== undefined) return engineId;
      let escaped = id;
      while (to.includes(escaped) || escaped === reserved) escaped += '#';
      return escaped;
    };
    const steps = request.steps.map((step) => {
      const sheetId = editSheetId(step);
      const translated = typeof sheetId === 'string' ? translateId(sheetId) : undefined;
      const source = editSource(step);
      if (source && typeof source.sheetId === 'string') {
        const reserved = sheetId !== source.sheetId ? translated : undefined;
        const sourceId = translateId(source.sheetId, reserved);
        if (hasRangeSource(step)) step = { ...step, source: { ...step.source, sheetId: sourceId } };
        if ((step.op === 'setCellInputs' || step.op === 'setFormulas') && step.copyFrom) {
          step = { ...step, copyFrom: { ...step.copyFrom, sheetId: sourceId } };
        }
      }
      if (translated === undefined) return step;
      if (step.op === 'setDefinedName' || step.op === 'deleteDefinedName') return { ...step, scope: translated };
      if (step.op === 'removeConditionalFormat') return { ...step, sheetId: translated };
      return 'target' in step ? { ...step, target: { ...step.target, sheetId: translated } } : step;
    });
    const result = strict({ ...request, steps });
    if (!result.ok && result.failure.code === 'missing-target' && result.failure.stepIndex !== undefined) {
      const { stepIndex, target } = result.failure;
      const originalStep = request.steps[stepIndex];
      const translatedStep = steps[stepIndex];
      const original = ([
        [editSheetId(originalStep), editSheetId(translatedStep)],
        [editSource(originalStep)?.sheetId, editSource(translatedStep)?.sheetId],
      ] as const).find(([id, translated]) => id !== undefined && !from.includes(id) && target?.sheetId === translated);
      if (target && original?.[0] !== undefined) {
        const sheetId = original[0];
        const message = original[1] === sheetId ? result.failure.message : `no sheet has the id ${JSON.stringify(sheetId)}`;
        return { ...result, failure: { ...result.failure, message, target: { ...target, sheetId } } };
      }
    }
    return translateWorkbookSheetIds(result, to, from);
  }
  const sheetId = (id: string) => {
    const translated = to[from.indexOf(id)];
    if (strict && translated === undefined) throw new WorkbookCommandRefusal('target-sheet-missing');
    return translated ?? id;
  };
  const translate = (item: unknown): unknown => {
    if (Array.isArray(item)) return item.map(translate);
    if (!item || typeof item !== 'object') return item;
    return Object.fromEntries(Object.entries(item).map(([key, field]) => [key,
      key === 'sheetId' && typeof field === 'string' ? sheetId(field) :
      (key === 'sheetIds' || key === 'changedSheets') && Array.isArray(field) ? field.map(sheetId) :
      translate(field)]));
  };
  return translate(value);
}

export function withStructureEditTargets<T extends XlsxEditResult | XlsxValidationResult>(
  request: XlsxEditRequest, before: string[], engine: string[], run: (request: XlsxEditRequest) => T,
): T {
  if (request.steps.length !== 1) return run(request);
  const step = request.steps[0]!;
  const id = 'target' in step ? step.target?.sheetId : 'sheetId' in step ? step.sheetId : undefined;
  let translated = id;
  if (id !== undefined && !before.includes(id) && engine.includes(id)) {
    let escaped = id;
    do { escaped += '#'; } while (engine.includes(escaped));
    translated = escaped;
    before = [...before, id];
    engine = [...engine, escaped];
  }
  const result = run({ ...request, steps: [translateWorkbookSheetIds(step, before, engine)] });
  if (result.ok && 'receipts' in result) return result;
  const mapped = translateWorkbookSheetIds(result, engine, before);
  if (!mapped.ok && mapped.failure.code === 'missing-target' && id !== translated) {
    return { ...mapped, failure: { ...mapped.failure, message: `no sheet has the id ${JSON.stringify(id)}` } };
  }
  return mapped;
}

function column(col: number): string {
  let text = '';
  for (let at = col + 1; at > 0; at = Math.floor((at - 1) / 26)) {
    text = String.fromCharCode(65 + (at - 1) % 26) + text;
  }
  return text;
}

function cellAddress(cell: CellPoint): string {
  if (!Number.isSafeInteger(cell.row) || cell.row < 0 || cell.row >= 1_048_576 ||
    !Number.isSafeInteger(cell.col) || cell.col < 0 || cell.col >= 16_384) {
    throw new WorkbookCommandRefusal('missing-target');
  }
  return `${column(cell.col)}${cell.row + 1}`;
}

function corners(range: XlsxRangeAddress): { start: CellPoint; end: CellPoint } {
  if (range.kind === 'rowCol') {
    cellAddress(range.start);
    cellAddress(range.end);
    if (range.start.row > range.end.row || range.start.col > range.end.col) {
      throw new WorkbookCommandRefusal('missing-target');
    }
    return { start: range.start, end: range.end };
  }
  const match = /^\$?([A-Za-z]+)\$?([1-9]\d*)(?::\$?([A-Za-z]+)\$?([1-9]\d*))?$/.exec(range.a1);
  if (!match) throw new WorkbookCommandRefusal('missing-target');
  const point = (letters: string, row: string): CellPoint => {
    let col = 0;
    for (const letter of letters.toUpperCase()) col = col * 26 + letter.charCodeAt(0) - 64;
    const cell = { row: Number(row) - 1, col: col - 1 };
    cellAddress(cell);
    return cell;
  };
  return corners({ kind: 'rowCol', start: point(match[1], match[2]),
    end: point(match[3] ?? match[1], match[4] ?? match[2]) });
}

export function resolveCommandTarget(
  handle: WorkbookHandle, target: XlsxRangeTarget, sheetIds = handle.sheetInfo().sheetIds
) {
  const sheet = sheetIds.indexOf(target.sheetId);
  if (sheet < 0) throw new WorkbookCommandRefusal('target-sheet-missing');
  const { start, end } = corners(target.range);
  return { sheet, start, end, range: `${cellAddress(start)}:${cellAddress(end)}` };
}

function validateSelection(handle: WorkbookHandle, state: WorkbookCommandState, selection: WorkbookCommandSelection): void {
  const { start, end } = resolveCommandTarget(handle, selection, state.sheetIds);
  if (selection.activeCell) {
    cellAddress(selection.activeCell);
    if (selection.activeCell.row < start.row || selection.activeCell.row > end.row ||
      selection.activeCell.col < start.col || selection.activeCell.col > end.col) {
      throw new WorkbookCommandRefusal('missing-target');
    }
  }
}

function sheetTarget(handle: WorkbookHandle, sheet: number, range: XlsxRangeAddress,
  sheetIds = handle.sheetInfo().sheetIds): XlsxRangeTarget {
  const sheetId = sheetIds[sheet];
  if (sheetId === undefined) throw new WorkbookCommandRefusal('missing-target');
  const target = { sheetId, range };
  resolveCommandTarget(handle, target, sheetIds);
  return target;
}

function cellTarget(handle: WorkbookHandle, sheet: number, row: number, col: number,
  sheetIds = handle.sheetInfo().sheetIds): XlsxRangeTarget {
  return sheetTarget(handle, sheet, { kind: 'rowCol', start: { row, col }, end: { row, col } }, sheetIds);
}

function checkedBatch(handle: WorkbookHandle, state: WorkbookCommandState,
  steps: Extract<XlsxEditStep, { op: 'setCellInputs' }>[]): void {
  if (!state.editableSheets || state.catalogDirty) {
    const catalog = handle.readCells({ ranges: [] });
    if (!catalog.ok) throw new Error(catalog.failure.message);
    state.editableSheets = catalog.sheets.map((sheet) => sheet.editable);
  }
  const expectVersion = handle.version();
  const encoder = new TextEncoder();
  const requestBytes = encoder.encode(JSON.stringify({ expectVersion, steps: [] })).length;
  let chunk: XlsxEditStep[] = [];
  let cells = 0;
  let text = 0;
  let bytes = requestBytes;
  const flush = () => {
    if (chunk.length === 0) return;
    const result = handle.validateEdits({ expectVersion, steps: chunk });
    if (!result.ok) {
      if (isTableHeaderRefusal(result.failure.message)) throw structuralRefusal(result.failure.message);
      throw new WorkbookCommandRefusal(result.failure.code, result);
    }
    chunk = [];
    cells = text = 0;
    bytes = requestBytes;
  };
  for (const step of steps) {
    const { start, end } = corners(step.target.range);
    const visits = (end.row - start.row + 1) * (end.col - start.col + 1);
    const units = step.op === 'setCellInputs' ? step.inputs.flat().reduce((sum, input) => sum + input.length, 0) : 0;
    const probe: XlsxEditStep = state.editableSheets[resolveCommandTarget(handle, step.target, state.info?.sheetIds).sheet]
      ? { op: 'patchStyle', target: step.target, patch: {} } : step;
    const size = encoder.encode(JSON.stringify(probe)).length + 1;
    if (chunk.length === MAX_VALIDATION_STEPS || cells + visits > workbookAdmissionBudget.cells ||
      text + units > MAX_VALIDATION_TEXT || bytes + size > MAX_VALIDATION_BYTES) flush();
    if (visits > workbookAdmissionBudget.cells || units > MAX_VALIDATION_TEXT || bytes + size > MAX_VALIDATION_BYTES) {
      throw new WorkbookCommandRefusal('limit-exceeded');
    }
    chunk.push(probe);
    cells += visits;
    text += units;
    bytes += size;
  }
  flush();
}

function inputSteps(handle: WorkbookHandle, edits: { sheet: number; row: number; col: number; input: string }[],
  sheetIds = handle.sheetInfo().sheetIds): Extract<XlsxEditStep, { op: 'setCellInputs' }>[] {
  const cells = new Map<string, typeof edits[number]>();
  for (const edit of edits) {
    cellTarget(handle, edit.sheet, edit.row, edit.col, sheetIds);
    cells.set(`${edit.sheet}:${edit.row}:${edit.col}`, edit);
  }
  const ordered = [...cells.values()].sort((a, b) => a.sheet - b.sheet || a.row - b.row || a.col - b.col);
  const steps: Extract<XlsxEditStep, { op: 'setCellInputs' }>[] = [];
  const rectangles = new Map<string, { step: Extract<XlsxEditStep, { op: 'setCellInputs' }>; cells: number; text: number }>();
  for (let at = 0; at < ordered.length;) {
    const first = ordered[at++];
    let last = first;
    const inputs = [first.input];
    let text = first.input.length;
    while (at < ordered.length && ordered[at].sheet === first.sheet &&
      ordered[at].row === first.row && ordered[at].col === last.col + 1 &&
      inputs.length < workbookAdmissionBudget.cells && text + ordered[at].input.length <= MAX_VALIDATION_TEXT) {
      last = ordered[at++];
      inputs.push(last.input);
      text += last.input.length;
    }
    const key = `${first.sheet}:${first.col}:${last.col}`;
    const previous = rectangles.get(key);
    if (previous?.step.target.range.kind === 'rowCol' && previous.step.target.range.end.row === first.row - 1 &&
      previous.cells + inputs.length <= workbookAdmissionBudget.cells && previous.text + text <= MAX_VALIDATION_TEXT) {
      previous.step.target.range.end.row = first.row;
      previous.step.inputs.push(inputs);
      previous.cells += inputs.length;
      previous.text += text;
    } else {
      const step: Extract<XlsxEditStep, { op: 'setCellInputs' }> = { op: 'setCellInputs',
        target: sheetTarget(handle, first.sheet, { kind: 'rowCol',
          start: { row: first.row, col: first.col }, end: { row: first.row, col: last.col } }, sheetIds), inputs: [inputs] };
      steps.push(step);
      rectangles.set(key, { step, cells: inputs.length, text });
    }
  }
  return steps;
}

function captureCommandFormat(handle: WorkbookHandle, sheet: number, range: string) {
  try { return handle.captureFormat(sheet, range); }
  catch (error) {
    if (error instanceof Error && !(isEngineTrap(error)) &&
      /^sheet \d+ is not an editable worksheet$/.test(error.message)) {
      throw new WorkbookCommandRefusal('unsupported');
    }
    throw error;
  }
}

function admitFormatting(handle: WorkbookHandle, sheet: number, range: string): void {
  const target = resolveCommandTarget(handle, sheetTarget(handle, sheet, { kind: 'a1', a1: range }));
  const catalog = handle.readCells({ ranges: [] });
  if (!catalog.ok) throw new Error(catalog.failure.message);
  if (!catalog.sheets[sheet].editable) {
    captureCommandFormat(handle, sheet, 'A1');
    throw new WorkbookCommandRefusal('locked-target');
  }
  if ((target.end.row - target.start.row + 1) * (target.end.col - target.start.col + 1) > 100_000) {
    throw new WorkbookCommandRefusal('limit-exceeded');
  }
}

function usedClearTarget(handle: WorkbookHandle, target: ReturnType<typeof resolveCommandTarget>) {
  if (target.end.row < XLSX_MAX_ROWS - 1 && target.end.col < XLSX_MAX_COLUMNS - 1) return target;
  const used = handle.selectionData(target.sheet, 0, 0, 'usedRange').usedRange;
  if (!used) return null;
  const start = { row: Math.max(target.start.row, used.top), col: Math.max(target.start.col, used.left) };
  const end = { row: Math.min(target.end.row, used.bottom), col: Math.min(target.end.col, used.right) };
  if (start.row > end.row || start.col > end.col) return null;
  return { ...target, start, end, range: `${cellAddress(start)}:${cellAddress(end)}` };
}

function resolveReplayOp(handle: WorkbookHandle, state: WorkbookCommandState, command: WorkbookCommand): WorkbookReplayOp {
  if (command.kind === 'select' || command.kind === 'setReadOnly' || command.kind === 'applyUpdate' || command.kind === 'collabPipe') {
    throw new WorkbookCommandRefusal('invalid-command');
  }
  const payload = command.payload;
  if (command.kind === 'applyOps' && 'toolbar' in payload) {
    const { toolbar } = payload;
    if (!toolbar.target) throw new WorkbookCommandRefusal('invalid-command');
    const resolved = resolveCommandTarget(handle, toolbar.target, state.sheetIds);
    const target = toolbar.id === 'clear' ? usedClearTarget(handle, resolved) : resolved;
    if (!target) return { method: 'editCells', args: [resolved.sheet, []] };
    if (toolbar.id === 'clear' &&
      (target.end.row - target.start.row + 1) * (target.end.col - target.start.col + 1) > workbookAdmissionBudget.cells) {
      throw new WorkbookCommandRefusal('limit-exceeded');
    }
    if (toolbar.id !== 'clear') admitFormatting(handle, target.sheet, target.range);
    const formatting = toolbar.id === 'clear' ? {} : handle.selectionFormatting(target.sheet, target.range);
    const merged = toolbar.id === 'merge' ? handle.mergedRanges(target.sheet, target.range) : [];
    const op = resolveWorkbookToolbar(toolbar, target, formatting, merged);
    if (!op) throw new WorkbookCommandRefusal('invalid-command');
    return op;
  }
  if (command.kind === 'applyFormat' && 'formatToken' in payload) {
    const format = state.formats.get(payload.formatToken);
    if (!format) throw new WorkbookCommandRefusal('invalid-command');
    const destination = resolveCommandTarget(handle, payload.target, state.sheetIds);
    return { method: 'applyFormat', args: [destination.sheet, destination.range, format] };
  }
  if (command.kind === 'applyFormat' && 'capturedFrom' in payload) {
    const destination = resolveCommandTarget(handle, payload.target, state.sheetIds);
    const source = resolveCommandTarget(handle, payload.capturedFrom, state.sheetIds);
    if ((source.end.row - source.start.row + 1) * (source.end.col - source.start.col + 1) > 100_000) {
      throw new WorkbookCommandRefusal('limit-exceeded');
    }
    return { method: 'applyFormat', args: [destination.sheet, destination.range,
      captureCommandFormat(handle, source.sheet, source.range)] };
  }
  if (!('args' in payload)) throw new WorkbookCommandRefusal('invalid-command');
  const op = { method: command.kind, args: [...payload.args], calculation: payload.calculation,
    ...('pictureId' in payload ? { pictureId: payload.pictureId } : {}) } as WorkbookReplayOp;
  if (command.kind === 'editCell' && command.payload.formatConventions) op.formatConventions = command.payload.formatConventions;
  const numericSheet = () => {
    if (state.bases.get(command.basis.version) !== state.sheetRevision) {
      throw new WorkbookCommandRefusal('stale-target');
    }
  };
  if (op.method === 'applyOps') {
    const sheets = [...state.sheetIds];
    let nextSheetId = state.nextSheetId;
    op.args[0] = op.args[0].map((value) => {
      const { target = payload.target, ...operation } = value as Record<string, unknown> & { target?: XlsxRangeTarget };
      if (target) {
        const resolved = resolveCommandTarget(handle, target, sheets);
        if (operation.type === 'removeSheet') operation.index = resolved.sheet;
        else if (operation.type === 'moveSheet') operation.from = resolved.sheet;
        else if ('sheet' in operation) operation.sheet = resolved.sheet;
        else throw new WorkbookCommandRefusal('invalid-command');
      } else if ('sheet' in operation || 'index' in operation || typeof operation.scope === 'number' || operation.type === 'moveSheet' || operation.type === 'setDefinedNames' || operation.type === 'restoreSheet' || operation.type === 'setTables' || operation.type === 'restoreTable') {
        numericSheet();
        if (sheets.length !== state.sheetIds.length || sheets.some((id, index) => id !== state.sheetIds[index])) {
          throw new WorkbookCommandRefusal('stale-target');
        }
      }
      if (operation.type === 'addSheet') sheets.splice(operation.index as number, 0, `command-sheet:${nextSheetId++}`);
      else if (operation.type === 'removeSheet') sheets.splice(operation.index as number, 1);
      else if (operation.type === 'moveSheet') {
        const [moved] = sheets.splice(operation.from as number, 1);
        sheets.splice(operation.to as number, 0, moved);
      }
      return operation;
    });
    return op;
  }
  if (op.method === 'propose') {
    op.args[2] = op.args[2].map((value) => {
      const { target = payload.target, ...edit } = value as typeof value & { target?: XlsxRangeTarget };
      if (target) edit.sheet = resolveCommandTarget(handle, target, state.sheetIds).sheet;
      else numericSheet();
      return edit;
    });
    return op;
  }
  if (payload.target) {
    const target = resolveCommandTarget(handle, payload.target, state.sheetIds);
    switch (op.method) {
      case 'editCell':
        if (target.start.row !== target.end.row || target.start.col !== target.end.col) {
          throw new WorkbookCommandRefusal('invalid-command');
        }
        op.args = [target.sheet, target.start.row, target.start.col, op.args[3]];
        break;
      case 'editCells': op.args[0] = target.sheet; break;
      case 'patchRangeStyle':
      case 'setNumberFormat':
      case 'applyFormat': op.args[0] = target.sheet; op.args[1] = target.range; break;
      case 'setActiveSheet': op.args[0] = target.sheet; break;
      case 'moveChart':
      case 'resizeChart':
      case 'addPicture':
      case 'movePicture':
      case 'resizePicture':
      case 'removePicture':
      case 'moveRange':
      case 'fillRange': op.args[0] = target.sheet; break;
      default: throw new WorkbookCommandRefusal('invalid-command');
    }
  } else if (['editCell', 'editCells', 'patchRangeStyle', 'setNumberFormat', 'applyFormat', 'setActiveSheet',
    'moveChart', 'resizeChart', 'addPicture', 'movePicture', 'resizePicture', 'removePicture',
    'moveRange', 'fillRange'].includes(op.method)) numericSheet();
  return op;
}

function preflight(handle: WorkbookHandle, state: WorkbookCommandState, op: WorkbookReplayOp, engineBatch: boolean): void {
  switch (op.method) {
    case 'applyEdits':
      if (engineBatch) break;
      if (op.args[0].expectVersion !== handle.version()) throw new WorkbookCommandRefusal('stale-version');
      for (const step of op.args[0].steps) {
        if ('target' in step) resolveCommandTarget(handle, step.target, state.sheetIds);
      }
      op.args[0] = translateWorkbookSheetIds(op.args[0], state.sheetIds, handle.sheetInfo().sheetIds);
      break;
    case 'editCell': {
      const [sheet, row, col, input] = op.args;
      checkedBatch(handle, state, [{ op: 'setCellInputs',
        target: cellTarget(handle, sheet, row, col, state.info?.sheetIds), inputs: [[input]] }]);
      break;
    }
    case 'editCells': {
      const [sheet, edits] = op.args;
      checkedBatch(handle, state, inputSteps(handle, edits.map((edit) => ({ ...edit, sheet })), state.info?.sheetIds));
      break;
    }
    case 'applyOps':
      for (const value of op.args[0]) {
        const operation = value as Record<string, unknown>;
        const dimension = operation.type === 'setColWidth' ? operation.width :
          operation.type === 'setRowHeight' ? operation.height : undefined;
        const maximum = operation.type === 'setColWidth' ? 255 : 409.5;
        if (dimension !== undefined && dimension !== null &&
          (typeof dimension !== 'number' || !Number.isFinite(dimension) || dimension < 0 || dimension > maximum)) {
          throw new WorkbookCommandRefusal('invalid-step');
        }
      }
      break;
    case 'patchRangeStyle':
    case 'setNumberFormat':
      admitFormatting(handle, op.args[0], op.args[1]);
      break;
    case 'propose':
      if (!handle.isProposalsAvailable()) throw new WorkbookCommandRefusal('unsupported');
      checkedBatch(handle, state, inputSteps(handle, op.args[2], state.info?.sheetIds));
      break;
    case 'acceptProposal':
      if (!handle.isProposalsAvailable()) throw new WorkbookCommandRefusal('unsupported');
      if (!handle.listProposals().some((proposal) => proposal.id === op.args[0])) {
        throw new WorkbookCommandRefusal('missing-target');
      }
      break;
    case 'applyFormat':
      admitFormatting(handle, op.args[0], op.args[1]);
      if (op.args[2].rows === 0 || op.args[2].columns === 0 ||
        op.args[2].formats.length !== op.args[2].rows * op.args[2].columns) {
        throw new WorkbookCommandRefusal('invalid-command');
      }
      break;
    case 'setActiveSheet':
    case 'moveChart':
    case 'resizeChart':
    case 'addPicture':
    case 'movePicture':
    case 'resizePicture':
    case 'removePicture':
    case 'moveRange': sheetTarget(handle, op.args[0], { kind: 'a1', a1: 'A1' }); break;
    case 'fillRange': {
      const [sheet, source, destination] = op.args;
      const target = sheetTarget(handle, sheet, { kind: 'a1', a1: source });
      resolveCommandTarget(handle, { sheetId: target.sheetId, range: { kind: 'a1', a1: destination } }, state.sheetIds);
      const from = corners({ kind: 'a1', a1: source });
      const to = corners({ kind: 'a1', a1: destination });
      if (from.start.row !== to.start.row || from.start.col !== to.start.col ||
        to.end.row < from.end.row || to.end.col < from.end.col) throw new WorkbookCommandRefusal('invalid-step');
      if ((to.end.row - to.start.row + 1) * (to.end.col - to.start.col + 1) > workbookAdmissionBudget.cells) {
        throw new WorkbookCommandRefusal('limit-exceeded');
      }
      break;
    }
  }
}

/**
 * What a structural edit was refused to protect, as an editor names it to the user: a chart,
 * a table, a pivot table, or anything else that names the cells the edit would move.
 */
export type WorkbookStructuralRefusalCause = 'chart' | 'table' | 'pivot' | 'fill' | 'other';

/** The structural refusal result an `unsupported` status carries: the engine's message and its cause. */
export interface WorkbookStructuralRefusalResult {
  failure: { code: 'unsupported'; cause: WorkbookStructuralRefusalCause; message: string };
}

const CREATED_TABLE_SHIFT = /^table .+ covers cells this edit would move, and tables cannot be moved yet$/;

/** A row or column edit that a table cannot follow. */
const TABLE_STAYS = /^Table .+\. Edit it in another application\.$/;

const INVALID_TABLE = new RegExp(`^(?:${[
  '.+ is not a built-in table style$',
  '.+ is not a valid table name: ',
  '.+ is already a defined name$',
  'a table named .+ already exists$',
  'a table needs at least one data row; ',
  'the table range is outside the sheet$',
  'the workbook has too many tables$',
  'the range overlaps ',
  'header cell [A-Z]+[1-9]\\d* ',
].join('|')})`);

const DATA_VALIDATION_SHIFT = /^a data validation on sheet .+ cannot be rewritten for this sheet edit$/;

function isTableHeaderRefusal(message: string): boolean {
  return message.startsWith('table header edit is unsupported: ');
}

/** Reads the cause from a structural refusal the engine raised. */
export function structuralRefusalCause(message: string): WorkbookStructuralRefusalCause {
  if (/^(?:chart |anchor \d+ of )/.test(message) || message === 'range move cannot safely preserve charts' ||
    message === 'fill cannot safely preserve charts anchored in the filled range') return 'chart';
  if (message === 'range move cannot safely preserve Excel tables' ||
    message === 'fill cannot safely preserve Excel tables' ||
    CREATED_TABLE_SHIFT.test(message) || TABLE_STAYS.test(message) || isTableHeaderRefusal(message)) return 'table';
  if (/^cannot move sheet \d+ tracks: table .+ covers the moved tracks$/.test(message)) return 'table';
  if (message === 'fill cannot safely preserve hyperlinks' ||
    message === 'fill cannot safely preserve comments' ||
    message === 'fill cannot safely preserve data validations' ||
    message === 'fill cannot safely preserve conditional formats') return 'fill';
  const part = /^(.+?) references cells this (?:edit would move|move would relocate), and it cannot be rewritten$/
    .exec(message)?.[1].toLowerCase().replace(/^\//, '');
  if (!part) return 'other';
  if (part.startsWith('xl/charts/') || part.startsWith('xl/drawings/')) return 'chart';
  if (part.startsWith('xl/tables/')) return 'table';
  if (part.startsWith('xl/pivottables/') || part.startsWith('xl/pivotcache/')) return 'pivot';
  return 'other';
}

function structuralRefusal(message: string): WorkbookCommandRefusal {
  const result: WorkbookStructuralRefusalResult = {
    failure: { code: 'unsupported', cause: structuralRefusalCause(message), message },
  };
  return new WorkbookCommandRefusal('unsupported', result);
}

export function classifyRefusal(error: unknown, method?: WorkbookReplayMethod): WorkbookCommandRefusal | undefined {
  if (error instanceof WorkbookCommandRefusal) return error;
  if (method === 'acceptProposal' && error instanceof StaleProposalError) {
    return new WorkbookCommandRefusal('stale-proposal', { cells: error.cells, targets: error.targets });
  }
  if (!(error instanceof Error) || isEngineTrap(error)) return undefined;
  if (isTableHeaderRefusal(error.message)) return structuralRefusal(error.message);
  if (/^(?:[A-Z]+[1-9]\d* is locked on protected sheet |sheet [\s\S]+ is protected(?: against [a-z ]+)?$|the workbook's structure is protected against [a-z ]+$)/.test(error.message)) {
    return new WorkbookCommandRefusal('locked-target', { ok: false, failure: { code: 'locked-target', message: error.message } });
  }
  const picture = method === 'addPicture' || method === 'movePicture' ||
    method === 'resizePicture' || method === 'removePicture';
  if ((picture || method === 'applyOps') && (
    error.message === 'structural operations are unavailable in collaborative mode' ||
    error.message === 'collaborative sheets can only be added at the end of the workbook'
  )) {
    return new WorkbookCommandRefusal('unsupported');
  }
  if (error.message === 'calculation context is unavailable for collaborative workbooks') {
    return new WorkbookCommandRefusal('unsupported');
  }
  if (method === 'undo' && error.message === "undo would remove a sheet that holds collaborators' edits") {
    return new WorkbookCommandRefusal('unsupported');
  }
  // the engine will not make the step, whatever it says
  if (method === 'undo' || method === 'redo') return structuralRefusal(error.message);
  if (['applyOps', 'patchRangeStyle', 'setNumberFormat', 'applyFormat', 'propose', 'acceptProposal'].includes(method ?? '') &&
    error.message === 'number format table is full') return new WorkbookCommandRefusal('limit-exceeded');
  if (method === 'applyOps' && (
    error.message === 'invalid collaborative workbook state: too many sheet merge edits' ||
    error.message === 'invalid collaborative workbook state: too many sheet hyperlink edits'
  )) {
    return new WorkbookCommandRefusal('limit-exceeded');
  }
  if (method === 'applyOps' && (
    TABLE_STAYS.test(error.message) ||
    error.message === 'In this workbook, insert or delete rows and columns in a step of their own.' ||
    /^formula at sheet \d+, [A-Z]+[1-9]\d* cannot be safely rewritten$/.test(error.message) ||
    /^(?:defined name|chart reference in) .+ cannot be safely rewritten$/.test(error.message) ||
    /^.+ references cells this edit would move, and it cannot be rewritten$/.test(error.message) ||
    /^anchor \d+ of .+ is held by two sheets that disagree on where it sits$/.test(error.message) ||
    /^chart .+ cannot change how it follows a grid edit$/.test(error.message) ||
    /^chart .+ cannot be resized: a one-cell extent is not written back$/.test(error.message) ||
    /^chart .+ cannot change its anchor kind$/.test(error.message) ||
    /^cannot move sheet \d+ tracks: .+$/.test(error.message) ||
    CREATED_TABLE_SHIFT.test(error.message) || DATA_VALIDATION_SHIFT.test(error.message)
  )) return structuralRefusal(error.message);
  if (method === 'applyOps' && (
    INVALID_TABLE.test(error.message) || error.message.startsWith('invalid data validation: ')
  )) return new WorkbookCommandRefusal('invalid-step');
  if (picture && error.message.startsWith('bad picture args: ')) return new WorkbookCommandRefusal('invalid-command');
  if (method === 'addPicture' && error.message.startsWith('bad picture at: ')) return new WorkbookCommandRefusal('invalid-step');
  if (picture || method === 'applyOps') {
    const message = error.message.replace(/^(?:unsupported edit|invalid collaborative workbook state): /, '');
    if (message.startsWith('invalid picture: ')) return new WorkbookCommandRefusal('invalid-step');
    switch (message) {
      case 'The picture is missing or has changed.':
        return new WorkbookCommandRefusal('stale-target');
      case "Use a unique, nonempty picture ID without '#'.":
        return new WorkbookCommandRefusal('invalid-command');
      case 'The picture is pinned or its anchor type has changed.':
      case 'The picture must have a positive size and fit on the worksheet.':
      case 'Use an intact PNG or JPEG with a matching content type.':
      case 'Use a picture description of at most 32,767 characters without control characters.':
      case 'A picture turned by this angle cannot be resized.':
      case 'Edit rows or columns first, then this picture in a separate step.':
      case 'The picture position is outside the stacking order.':
      case 'A new picture needs a one-cell anchor.':
        return new WorkbookCommandRefusal('invalid-step');
      case 'The picture exceeds 8 MiB.':
      case 'The picture must contain between 1 and 16,777,216 pixels.':
      case 'The workbook has no room for this picture.':
      case 'This drawing has too many objects.':
        return new WorkbookCommandRefusal('limit-exceeded');
      case 'Two sheets share this drawing.':
      case 'This worksheet drawing is missing, unreadable or uses a strict namespace.':
        return new WorkbookCommandRefusal('unsupported');
    }
  }
  if (method === 'resizeChart' &&
    /^(?:chart .+ is pinned to the sheet and cannot be resized|chart .+ cannot be resized: a one-cell extent is not written back|chart .+ cannot be resized to that size)$/.test(error.message)) {
    return structuralRefusal(error.message);
  }
  if (method === 'moveRange' && (
    /^range move cannot safely preserve .+$/.test(error.message) ||
    /^.+ contains worksheet features a cell move cannot safely preserve$/.test(error.message) ||
    /^.+ references cells this move would relocate, and it cannot be rewritten$/.test(error.message) ||
    error.message === 'Cells with pictures stay where they are.'
  )) return structuralRefusal(error.message);
  if (method === 'fillRange' && /^fill cannot safely preserve .+$/.test(error.message)) {
    return structuralRefusal(error.message);
  }
  if (method === 'applyOps' &&
    /^chart frame .+ does not hold the chart part and anchor this op was recorded against; its drawing has changed$/.test(error.message)) {
    return new WorkbookCommandRefusal('stale-target');
  }
  if ((method === 'editCell' || method === 'editCells' || method === 'propose' || method === 'acceptProposal' || method === 'moveRange') &&
    /^(?:cell number must be finite|cell text exceeds Excel's length limit|formula exceeds the length limit)$/.test(error.message)) {
    return new WorkbookCommandRefusal('invalid-step');
  }
  if (method === 'fillRange' && (
    /^(?:fill destination must start at the source's top-left cell and contain it|fill cannot copy a formula above the length limit)$/.test(error.message)
  )) return new WorkbookCommandRefusal('invalid-step');
  if ((method === 'applyOps' || method === 'patchRangeStyle' || method === 'setNumberFormat' || method === 'applyFormat') &&
    (/^(?:font family must not be empty|font size must be between 1 and 400|captured format dimensions do not match its cells)$/.test(error.message) ||
      /^invalid color .*; expected #rrggbb$/.test(error.message))) {
    return new WorkbookCommandRefusal('invalid-step');
  }
  if (method === 'applyOps' && (
    /^the anchor of .+ would leave the sheet grid$/.test(error.message) ||
    /^defined name .+ has a formula above the length limit$/.test(error.message) ||
    /^(?:chart reference exceeds the supported length|chart reference contains a character xml cannot carry|sheet name contains a character xml cannot carry, and the workbook references the sheet)$/.test(error.message) ||
    /^the (?:data validation|extension data validation|extension conditional format|sparkline|extension) formulas on sheet .+ cannot follow the sheet (?:rename|removal)$/.test(error.message)
  )) return new WorkbookCommandRefusal('invalid-step');
  if ((method === 'applyOps' || method === 'moveChart' || method === 'resizeChart' || picture) &&
    /^(?:anchor offset is out of range|anchor extent is not positive|anchor corners are inverted or coincident|anchor cell is outside the worksheet grid|anchor extends beyond the worksheet grid)$/.test(error.message)) {
    return new WorkbookCommandRefusal('invalid-step');
  }
  if ((method === 'applyOps' && /^bad ops: /.test(error.message)) ||
    (method === 'resizeChart' && /^bad chart resize args: /.test(error.message)) ||
    (method === 'patchRangeStyle' && /^bad style args: /.test(error.message)) ||
    (method === 'applyFormat' && /^bad format args: /.test(error.message)) ||
    (method === 'editCells' && /^bad edit args: /.test(error.message)) ||
    (method === 'moveRange' && /^bad (?:move range args|range|move destination): /.test(error.message)) ||
    (method === 'fillRange' && /^bad (?:fill args|range): /.test(error.message)) ||
    (method === 'applyEdits' && /^malformed request: /.test(error.message))) {
    return new WorkbookCommandRefusal('invalid-command');
  }
  if ((method === 'applyOps' || method === 'moveChart' || method === 'resizeChart' || picture || method === 'moveRange' || method === 'fillRange') && (
    /^(?:sheet(?: index)?|row|column) \d+ (?:is )?out of range$/.test(error.message) ||
    /^cell row \d+, column \d+ is out of range$/.test(error.message) ||
    /^sheet \d+ is not an editable worksheet$/.test(error.message) ||
    /^invalid sheet name: /.test(error.message) ||
    /^duplicate sheet name: /.test(error.message) ||
    /^(?:row|column) operation (?:count must be positive|exceeds sheet bounds)$/.test(error.message) ||
    /^range \d+x\d+ exceeds the \d+-cell copy cap$/.test(error.message) ||
    /^(?:workbook has no sheets|sheet contains too many hyperlinks|hyperlink must have a destination|hyperlink field exceeds its length limit)$/.test(error.message) ||
    /^workbook contains (?:a non-finite cell number|cell text above Excel's length limit|a formula above the length limit|an invalid cell style index|an invalid column width|an invalid row height|overlapping merged ranges)$/.test(error.message) ||
    /^no chart frame on this sheet is named /.test(error.message) ||
    /^chart .+ is pinned to the sheet and cannot be moved$/.test(error.message) ||
    /^(?:row|column) insertion would (?:discard content at|push a chart anchor past) the sheet boundary$/.test(error.message) ||
    /^(?:freeze pane is out of range|range start must be above and left of range end|restore sheet operations are internal)$/.test(error.message)
  )) return new WorkbookCommandRefusal('invalid-step');
  return undefined;
}

export interface WorkbookCommandState {
  historyReset?: boolean;
  identity: CommandIdentity;
  epoch: number;
  throughSeq: number;
  selection: WorkbookCommandSelection;
  readOnly: boolean;
  allowHostProposals?: boolean;
  statuses: Map<number, CommandStatus>;
  pipeFrameBytes?: Map<number, number>;
  bases: Map<string, number>;
  sheetRevision: number;
  editState?: WorkbookEditState;
  info?: SheetInfo;
  editableSheets?: boolean[];
  hiddenSheets?: boolean[];
  formattingDirty?: boolean;
  mergesDirty?: boolean;
  catalogDirty?: boolean;
  formattingSelection?: string;
  publishedSelection?: string;
  sheetIds: string[];
  nextSheetId: number;
  collaborative?: boolean;
  calculation: WorkbookCalculationContext | null;
  formats: Map<string, CapturedFormat>;
  historySelections: ({
    before: WorkbookCommandSelection; after: WorkbookCommandSelection;
    beforeSheets: string[]; afterSheets: string[];
  } | undefined)[];
}

export function createWorkbookCommandState(
  identity: CommandIdentity, basis: CommandBasis, selection: WorkbookCommandSelection,
  sheetIds: string[], calculation: WorkbookCalculationContext | null = null
): WorkbookCommandState {
  return { identity, epoch: basis.epoch, throughSeq: 0, selection, readOnly: false,
    statuses: new Map(), bases: new Map([[basis.version, 0]]), sheetRevision: 0, historySelections: [],
    sheetIds: [...sheetIds], nextSheetId: sheetIds.length, calculation, formats: new Map() };
}

export function projectEditState(handle: WorkbookHandle, state: WorkbookCommandState): Partial<WorkbookEditState> | undefined {
  const previous = state.editState;
  const catalogChanged = !previous || state.catalogDirty;
  if (!state.info || catalogChanged) state.info = handle.sheetInfo();
  const info = state.info;
  if (!state.editableSheets || catalogChanged) {
    const catalog = handle.readCells({ ranges: [] });
    if (!catalog.ok) throw new Error(catalog.failure.message);
    state.editableSheets = catalog.sheets.map((sheet) => sheet.editable);
    state.hiddenSheets = catalog.sheets.map((sheet) => sheet.visibility === 'hidden' || sheet.visibility === 'veryHidden');
  }
  const history = handle.historyState();
  const selected = JSON.stringify(state.selection);
  const selectionChanged = state.formattingSelection !== selected;
  let formatting = previous?.formatting;
  let mergedRanges = previous?.mergedRanges;
  let formattingAvailable = previous?.formattingAvailable ?? false;
  let selectionEditable = previous?.selectionEditable ?? false;
  if (!formatting || state.formattingDirty || selectionChanged) {
    const target = resolveCommandTarget(handle, state.selection, state.sheetIds);
    const { sheet, start, end } = target;
    selectionEditable = state.editableSheets[sheet];
    formattingAvailable = selectionEditable && (end.row - start.row + 1) * (end.col - start.col + 1) <= 100_000;
    formatting = formattingAvailable ? handle.selectionFormatting(sheet, target.range) : {};
  }
  if (!mergedRanges || state.mergesDirty || selectionChanged) {
    const target = resolveCommandTarget(handle, state.selection, state.sheetIds);
    mergedRanges = handle.mergedRanges(target.sheet, target.range);
  }
  state.formattingSelection = selected;
  state.formattingDirty = state.mergesDirty = state.catalogDirty = false;
  const next: WorkbookEditState = { canUndo: history.canUndo, canRedo: history.canRedo,
    formatting, formattingAvailable, selectionEditable, mergedRanges: mergedRanges ?? [],
    calculation: handle.calculationStatus(),
    sheets: catalogChanged ? state.sheetIds.map((id, index) => ({ id, index, name: info.sheetNames[index],
      ...(state.hiddenSheets?.[index] ? { hidden: true as const } : {}) })) : previous!.sheets,
    activeSheet: info.activeSheet, readOnly: state.readOnly,
    ...(state.historyReset ? { historyReset: true } : {}) };
  const changed: Partial<WorkbookEditState> = {};
  for (const key of Object.keys(next) as (keyof WorkbookEditState)[]) {
    if (!previous || previous[key] !== next[key] && JSON.stringify(previous[key]) !== JSON.stringify(next[key])) {
      Object.assign(changed, { [key]: next[key] });
    }
  }
  state.editState = next;
  return Object.keys(changed).length > 0 ? changed : undefined;
}

/** Carries the command ids across a topology change, which a collaborative engine identifies by stable sheet keys. */
function rebaseSheetIds(handle: WorkbookHandle, state: WorkbookCommandState, before: string[]): void {
  const info = handle.sheetInfo();
  if (info.sheetIds.length === before.length && info.sheetIds.every((id, index) => id === before[index])) return;
  const commandIds = new Map(before.map((id, index) => [id, state.sheetIds[index]]));
  state.sheetIds = info.sheetIds.map((id) => commandIds.get(id) ?? id);
  state.sheetRevision += 1;
  if (!state.sheetIds.includes(state.selection.sheetId)) {
    state.selection = { sheetId: state.sheetIds[info.activeSheet], range: { kind: 'a1', a1: 'A1' } };
  }
}

function updateStandaloneSheetOrder(state: WorkbookCommandState, value: unknown): void {
  const operation = value as { type: string; index: number; from: number; to: number };
  if (operation.type === 'addSheet') state.sheetIds.splice(operation.index, 0, `command-sheet:${state.nextSheetId++}`);
  else if (operation.type === 'removeSheet') state.sheetIds.splice(operation.index, 1);
  else if (operation.type === 'moveSheet') {
    const [moved] = state.sheetIds.splice(operation.from, 1);
    state.sheetIds.splice(operation.to, 0, moved);
  }
}

export function synchronizeStructureEditCatalog(handle: WorkbookHandle, state: WorkbookCommandState,
  step: XlsxEditStep, beforeSheetIds: string[], beforeEngineIds: string[]): void {
  if (state.collaborative) {
    rebaseSheetIds(handle, state, beforeEngineIds);
  } else {
    switch (step.op) {
      case 'addSheet':
        updateStandaloneSheetOrder(state, { type: step.op, index: step.index ?? beforeSheetIds.length });
        break;
      case 'removeSheet':
        updateStandaloneSheetOrder(state, { type: step.op, index: beforeSheetIds.indexOf(step.sheetId) });
        break;
      case 'moveSheet':
        updateStandaloneSheetOrder(state, { type: step.op, from: beforeSheetIds.indexOf(step.sheetId), to: step.index });
        break;
    }
    if (beforeSheetIds.length !== state.sheetIds.length || beforeSheetIds.some((id, index) => id !== state.sheetIds[index])) {
      state.sheetRevision += 1;
    }
  }
  state.formattingDirty = state.mergesDirty = state.catalogDirty = true;
  state.info = handle.sheetInfo();
  if (!state.sheetIds.includes(state.selection.sheetId)) {
    state.selection = { sheetId: state.sheetIds[state.info.activeSheet], range: { kind: 'a1', a1: 'A1' } };
  }
}

export function translateStructureEditResult(result: XlsxEditResult, beforeSheetIds: string[], beforeEngineIds: string[],
  sheetIds: string[], engineIds: string[]): XlsxEditResult {
  if (!result.ok) return result;
  const mapped = translateWorkbookSheetIds(result, engineIds, sheetIds);
  mapped.receipts = mapped.receipts.map((receipt, index) => ({
    ...receipt, target: translateWorkbookSheetIds(result.receipts[index].target, beforeEngineIds, beforeSheetIds),
  }));
  return mapped;
}

function applyIntent(handle: WorkbookHandle, state: WorkbookCommandState, command: WorkbookCommand,
  applyPipe?: (payload: PipeCommandPayload<AwarenessCursor>) => void): CommandStatus {
  validateWorkbookCommandPayload(command, state.pipeFrameBytes);
  if (command.kind !== 'applyEdits' || !command.payload.fallbackInputs) {
    return applyValidatedIntent(handle, state, command, applyPipe);
  }
  const { args: [request], fallbackInputs: inputs, fallbackKept, selection, calculation } = command.payload;
  const [step] = request.steps;
  if (step.op !== 'copyRange' || step.source.range.kind !== 'rowCol' ||
    step.target.range.kind !== 'rowCol') throw new WorkbookCommandRefusal('invalid-command');
  const expectVersion = handle.version();
  const paste = prepareRangePaste(state, handle, state.sheetIds, step, inputs, request.expectVersion, expectVersion);
  const nowSerial = calculation?.nowSerial ?? state.calculation?.nowSerial ?? localNowSerial(Date.now());
  for (const attempt of paste.steps) {
    try {
      const status = applyValidatedIntent(handle, state, { ...command, payload: {
        ...command.payload, args: [{ ...request, expectVersion, steps: [attempt], calculation: { nowSerial } }],
      } });
      if (status.status !== 'refused') {
        paste.committed(handle.version());
        return status;
      }
    } catch (error) {
      if (!(error instanceof WorkbookCommandRefusal) || handle.version() !== expectVersion) throw error;
    }
  }
  const { start } = step.target.range;
  const end = pastesMergedCell(step, inputs) ? start : step.target.range.end;
  const origin = step.source.range.start;
  const kept = new Set(fallbackKept?.map(({ row, col }) => `${row}:${col}`));
  const edits = [];
  for (let row = start.row; row <= end.row; row++) {
    const dr = (row - start.row) % inputs.length;
    const line = inputs[dr];
    for (let col = start.col; col <= end.col; col++) {
      const dc = (col - start.col) % line.length;
      const input = line[dc];
      if (kept.size && kept.has(`${row}:${col}`)) continue;
      edits.push(input.startsWith('=')
        ? { row, col, input, copyFrom: { row: origin.row + dr, col: origin.col + dc } }
        : { row, col, input: pasteInput(input) });
    }
  }
  return applyIntent(handle, state, { ...command, kind: 'editCells', payload: {
    args: [resolveCommandTarget(handle, step.target, state.sheetIds).sheet, edits],
    target: step.target, selection, calculation,
  } });
}

function applyValidatedIntent(handle: WorkbookHandle, state: WorkbookCommandState, command: WorkbookCommand,
  applyPipe?: (payload: PipeCommandPayload<AwarenessCursor>) => void): CommandStatus {
  if (command.frame && command.frame.sheet >= handle.sheetCount()) throw new WorkbookCommandRefusal('missing-target');
  if (isWorkbookCalculationContextCommand(command.kind) && 'context' in command.payload) {
    const payload = command.payload;
    const context = payload.context === null && 'calculation' in payload
      ? payload.calculation as WorkbookCalculationContext : payload.context as WorkbookCalculationContext | null;
    const status = { seq: command.seq, status: 'noop' as const, committed: false };
    try { handle.setCalculationContext(context); }
    catch (error) {
      if (error instanceof TypeError) return { ...status, result: error.message };
      throw error;
    }
    state.calculation = context;
    return status;
  }
  if (command.kind === 'collabPipe') {
    if (!applyPipe) throw new WorkbookCommandRefusal('unsupported');
    const before = handle.version();
    const engineSheets = handle.sheetInfo().sheetIds;
    applyPipe(command.payload);
    rebaseSheetIds(handle, state, engineSheets);
    const limits = state.pipeFrameBytes ??= new Map();
    for (const op of command.payload.ops) {
      if (op.op === 'create') {
        if (!limits.has(command.payload.provider)) limits.set(command.payload.provider, op.options.maxFrameBytes ?? DEFAULT_MAX_FRAME_BYTES);
      } else if (!limits.has(command.payload.provider)) break;
      else if (op.op === 'destroy') limits.delete(command.payload.provider);
    }
    const changed = handle.version() !== before;
    if (changed) state.formattingDirty = state.mergesDirty = state.catalogDirty = true;
    return { seq: command.seq, status: changed ? 'applied' : 'noop', committed: changed,
      ...(changed ? { result: { remoteUpdate: true, proposals: handle.listProposals() } } : {}) };
  }
  if (command.kind === 'applyUpdate') {
    const before = handle.version();
    const engineSheets = handle.sheetInfo().sheetIds;
    let refusedUpdate = false;
    for (const update of [command.payload.update, ...command.payload.updates ?? []]) {
      const at = handle.version();
      try { handle.applyUpdate(update); }
      catch (error) {
        if (!(error instanceof Error) || isEngineTrap(error) || handle.version() !== at) throw error;
        if (at === before) throw new WorkbookCommandRefusal('invalid-update');
        refusedUpdate = true;
        break;
      }
    }
    rebaseSheetIds(handle, state, engineSheets);
    state.formattingDirty = state.mergesDirty = state.catalogDirty = true;
    return { seq: command.seq, status: handle.version() === before ? 'noop' : 'applied',
      committed: handle.version() !== before, result: { remoteUpdate: true, proposals: handle.listProposals(),
        ...refusedUpdate ? { refusedUpdate: 'invalid-update' } : {} } };
  }
  if (command.kind === 'select') {
    validateSelection(handle, state, command.payload.selection);
    const changed = JSON.stringify(state.selection) !== JSON.stringify(command.payload.selection);
    state.selection = structuredClone(command.payload.selection);
    return { seq: command.seq, status: changed ? 'applied' : 'noop', committed: false };
  }
  if (command.kind === 'setReadOnly') {
    const changed = state.readOnly !== command.payload.readOnly ||
      Boolean(state.allowHostProposals) !== Boolean(command.payload.allowHostProposals);
    state.readOnly = command.payload.readOnly;
    state.allowHostProposals = command.payload.allowHostProposals === true;
    return { seq: command.seq, status: changed ? 'applied' : 'noop', committed: false };
  }
  const refreshProposals = command.kind === 'applyOps' && 'toolbar' in command.payload &&
    command.payload.toolbar.id === 'refreshProposals';
  if (command.kind === 'setActiveSheet' && command.payload.expectVersion !== undefined &&
    command.payload.expectVersion !== handle.version()) throw new WorkbookCommandRefusal('stale-version');
  const hostProposal = state.allowHostProposals &&
    (command.kind === 'propose' || command.kind === 'acceptProposal' || command.kind === 'rejectProposal');
  if (state.readOnly && !hostProposal && command.kind !== 'setActiveSheet' && !refreshProposals) throw new WorkbookCommandRefusal('read-only');
  if (command.payload.selection) validateSelection(handle, state, command.payload.selection);
  if (command.kind === 'recalculate') {
    const before = handle.version();
    const { calculation } = command.payload;
    if (calculation) handle.setCalculationContext(calculation);
    const result = handle.recalculate();
    if (calculation) state.calculation = { ...calculation };
    const committed = handle.version() !== before;
    return { seq: command.seq, status: committed ? 'applied' : 'noop', committed, result };
  }
  if (refreshProposals) {
    return { seq: command.seq, status: 'applied', committed: false, result: { proposals: handle.listProposals() } };
  }
  if (command.kind === 'applyOps' && 'toolbar' in command.payload && command.payload.toolbar.id === 'paintFormat') {
    const { target } = command.payload.toolbar;
    if (!target) throw new WorkbookCommandRefusal('invalid-command');
    const resolved = resolveCommandTarget(handle, target, state.sheetIds);
    admitFormatting(handle, resolved.sheet, resolved.range);
    const format = captureCommandFormat(handle, resolved.sheet, resolved.range);
    const bytes = globalThis.crypto.getRandomValues(new Uint8Array(16));
    const token = `format:${Array.from(bytes, (byte) => byte.toString(16).padStart(2, '0')).join('')}`;
    state.formats.set(token, format);
    if (state.formats.size > FORMAT_TOKEN_CACHE_SIZE) state.formats.delete(state.formats.keys().next().value!);
    if (command.payload.selection) state.selection = structuredClone(command.payload.selection);
    const result: WorkbookFormatTokenResult = { formatToken: token };
    return { seq: command.seq, status: 'applied', committed: false, result };
  }
  const op = resolveReplayOp(handle, state, command);
  const structure = op.method === 'applyEdits' ? findStructureEdit(op.args[0]) : undefined;
  const layoutBatch = !structure && op.method === 'applyEdits' && hasLayoutEdit(op.args[0]);
  const engineBatch = !!structure || layoutBatch ||
    op.method === 'applyEdits' && hasEngineBatchEdit(op.args[0].steps);
  preflight(handle, state, op, engineBatch);
  if (op.method === 'setActiveSheet' && command.payload.selection &&
    state.sheetIds[op.args[0]] !== command.payload.selection.sheetId) throw new WorkbookCommandRefusal('invalid-command');
  const before = handle.version();
  const beforeActiveSheet = state.info?.activeSheet ?? handle.sheetInfo().activeSheet;
  const history = handle.historyState();
  const beforeSelection = structuredClone(state.selection);
  const beforeSheetIds = [...state.sheetIds];
  const structureEngineIds = structure ? handle.sheetInfo().sheetIds : undefined;
  const engineSheets = state.collaborative && (op.method === 'undo' || op.method === 'redo' || op.method === 'applyOps' &&
    op.args[0].some((value) => (value as { type: string }).type === 'addSheet')) ? handle.sheetInfo().sheetIds : undefined;
  let result: ReturnType<typeof applyWorkbookReplayOp>;
  try {
    if (op.calculation) handle.setCalculationContext(op.calculation);
    if (op.method === 'applyEdits' && structureEngineIds) {
      result = withStructureEditTargets(op.args[0], beforeSheetIds, structureEngineIds,
        (request) => handle.applyEdits(request));
    } else if (op.method === 'applyEdits' && engineBatch) {
      result = translateWorkbookSheetIds(op.args[0], beforeSheetIds, handle.sheetInfo().sheetIds,
        (request) => handle.applyEdits(request));
    } else {
      result = applyWorkbookReplayOp(handle, op);
    }
  } catch (error) {
    const refusal = classifyRefusal(error, op.method);
    if (refusal && handle.version() === before) {
      if (op.calculation) handle.setCalculationContext(state.calculation);
      throw refusal;
    }
    throw new SessionFailure(isEngineTrap(error) ? 'trap' : 'crash',
      `Workbook command failed at sequence ${command.seq} (${command.kind})`,
      error instanceof Error ? error.message : String(error));
  }
  if (workbookReplayRefused(result)) {
    if (op.method !== 'applyEdits' || handle.version() !== before) {
      throw new SessionFailure('crash', 'Workbook command failed after dispatch');
    }
    const refused = result as Extract<ReturnType<WorkbookHandle['applyEdits']>, { ok: false }>;
    if (op.calculation) handle.setCalculationContext(state.calculation);
    if (engineBatch) return { seq: command.seq, status: 'refused', reason: refused.failure.code,
      committed: false, affectedSeqs: [command.seq], result: refused };
    throw new WorkbookCommandRefusal(refused.failure.code, refused);
  }
  if (op.calculation) state.calculation = { ...op.calculation };
  const committed = handle.version() !== before;
  const afterHistory = handle.historyState();
  if (committed && structure && structureEngineIds) {
    synchronizeStructureEditCatalog(handle, state, structure, beforeSheetIds, structureEngineIds);
  } else if (committed && engineSheets) rebaseSheetIds(handle, state, engineSheets);
  else if (committed && op.method === 'applyOps') {
    for (const value of op.args[0]) updateStandaloneSheetOrder(state, value);
  }
  if (op.method === 'undo' || op.method === 'redo') {
    if (committed) {
      const depth = op.method === 'undo' ? history.undoDepth : afterHistory.undoDepth;
      const anchor = state.historySelections[depth];
      if (anchor) {
        if (!engineSheets) state.sheetIds = [...(op.method === 'undo' ? anchor.beforeSheets : anchor.afterSheets)];
        state.selection = structuredClone(op.method === 'undo' ? anchor.before : anchor.after);
        const sheet = state.sheetIds.indexOf(state.selection.sheetId);
        if (sheet >= 0) handle.setActiveSheet(sheet);
      }
    }
  } else if (command.payload.selection) state.selection = structuredClone(command.payload.selection);
  if (committed) {
    if (op.method === 'undo' || op.method === 'redo') {
      state.formattingDirty = state.mergesDirty = true;
      state.catalogDirty = true;
    } else if (op.method === 'applyOps') {
      const types = op.args[0].map((value) => (value as { type: string }).type);
      const movesCells = types.some((type) => ['insertRows', 'deleteRows', 'insertCols', 'deleteCols', 'addSheet', 'removeSheet', 'moveSheet'].includes(type));
      state.formattingDirty = movesCells || types.some((type) =>
        ['setCell', 'patchRangeStyle', 'setRangeNumberFormat', 'applyRangeFormat', 'restoreColStyles'].includes(type));
      state.mergesDirty = movesCells || types.some((type) => ['mergeCells', 'unmergeCells'].includes(type));
      state.catalogDirty = types.some((type) => ['addSheet', 'removeSheet', 'moveSheet', 'renameSheet'].includes(type));
    } else if (op.method === 'applyEdits') {
      const batch = result as ReturnType<WorkbookHandle['applyEdits']>;
      const { steps } = op.args[0];
      if (Array.prototype.some.call(steps, (step: XlsxEditStep) => step.op === 'copyRange')) {
        state.mergesDirty = true;
      }
      if (layoutBatch && batch.ok) {
        const layoutChanged = batch.receipts.some((receipt) => receipt.changed && receipt.changedCells.length === 0 &&
          steps[receipt.stepIndex].op !== 'copyRange' && !isRuleOrNameEdit(steps[receipt.stepIndex]));
        if (layoutChanged) state.mergesDirty = state.catalogDirty = true;
      }
      if (Array.prototype.some.call(steps, (step: XlsxEditStep) =>
        step.op === 'patchStyle' || step.op === 'setNumberFormat' || hasRangeSource(step))) {
        state.formattingDirty = true;
      }
    } else if (op.method === 'patchRangeStyle' || op.method === 'setNumberFormat' ||
      op.method === 'applyFormat' || op.method === 'acceptProposal' || op.method === 'moveRange' ||
      op.method === 'fillRange') {
      state.formattingDirty = true;
    }
    if (!structure && (beforeSheetIds.length !== state.sheetIds.length ||
      beforeSheetIds.some((id, index) => id !== state.sheetIds[index]))) {
      state.sheetRevision += 1;
    }
  }
  const info = !state.info || state.catalogDirty || op.method === 'setActiveSheet' ||
    op.method === 'undo' || op.method === 'redo' ? handle.sheetInfo() : state.info;
  state.info = info;
  if (!state.sheetIds.includes(state.selection.sheetId) ||
    op.method === 'setActiveSheet' && !command.payload.selection && beforeActiveSheet !== info.activeSheet) {
    state.selection = { sheetId: state.sheetIds[info.activeSheet], range: { kind: 'a1', a1: 'A1' } };
  }
  if (op.method !== 'undo' && op.method !== 'redo') {
    if (committed && afterHistory.undoDepth > history.undoDepth) {
      if (state.historySelections.length > history.undoDepth + 1) state.historySelections.length = history.undoDepth + 1;
      let after = structuredClone(state.selection);
      if (op.method === 'editCell') {
        const [sheet, row, col] = op.args;
        after = { sheetId: state.sheetIds[sheet], activeCell: { row, col },
          range: { kind: 'rowCol', start: { row, col }, end: { row, col } } };
      }
      state.historySelections[afterHistory.undoDepth] = { before: beforeSelection, after,
        beforeSheets: beforeSheetIds, afterSheets: [...state.sheetIds] };
    }
  }
  const stateChanged = op.method === 'setActiveSheet' ? beforeActiveSheet !== info.activeSheet ||
    JSON.stringify(beforeSelection) !== JSON.stringify(state.selection) :
    op.method === 'propose' || op.method === 'acceptProposal' || op.method === 'rejectProposal' && result === true;
  const translated = structureEngineIds
    ? translateStructureEditResult(result as XlsxEditResult, beforeSheetIds, structureEngineIds, state.sheetIds, info.sheetIds)
    : engineBatch || result === undefined ? result : translateWorkbookSheetIds(result, info.sheetIds, state.sheetIds);
  return { seq: command.seq, status: committed || stateChanged ? 'applied' : 'noop', committed,
    ...(result === undefined ? {} : { result: translated }) };
}

export function applyWorkbookCommand(
  handle: WorkbookHandle, state: WorkbookCommandState, command: WorkbookCommand
): WorkbookWireAck {
  validateWorkbookCommandEnvelope(command);
  if (command.session !== state.identity.session || command.incarnation !== state.identity.incarnation ||
    command.basis.epoch !== state.epoch) throw new Error('Workbook command identity or epoch mismatch');
  const cached = state.statuses.get(command.seq);
  if (cached) return { throughSeq: state.throughSeq, version: handle.version(), statuses: [cached] };
  if (command.seq !== state.throughSeq + 1) throw new Error(`Expected workbook command sequence ${state.throughSeq + 1}`);
  const dependency = command.afterSeq === undefined ? undefined : state.statuses.get(command.afterSeq);
  const remote = command.kind === 'applyUpdate' || command.kind === 'collabPipe';
  const refused = !remote && command.afterSeq !== undefined && !dependency ? 'dependency-expired' : undefined;
  const cancelled = !remote && (dependency?.status === 'refused' || dependency?.status === 'cancelled');
  const reply = applyWorkbookCommandIntent(handle, state, command, refused, cancelled);
  state.throughSeq = command.seq;
  state.statuses.set(command.seq, structuredClone(reply.statuses[0]));
  if (state.statuses.size > STATUS_CACHE_SIZE) state.statuses.delete(state.statuses.keys().next().value!);
  return reply;
}

export function applyWorkbookCommandIntent(
  handle: WorkbookHandle, state: WorkbookCommandState, command: WorkbookCommand,
  refusal?: string, cancelled = false, applyPipe?: (payload: PipeCommandPayload<AwarenessCursor>) => void
): WorkbookWireAck {
  let status: CommandStatus;
  const remote = command.kind === 'applyUpdate' || command.kind === 'collabPipe';
  try {
    if (refusal && !remote) throw new WorkbookCommandRefusal(refusal);
    if (cancelled && !remote) {
      status = { seq: command.seq, status: 'cancelled', reason: 'dependency-refused', committed: false,
        affectedSeqs: [command.seq] };
    } else {
      if (!remote && !state.bases.has(command.basis.version)) throw new WorkbookCommandRefusal('stale-basis');
      status = applyIntent(handle, state, command, applyPipe);
    }
  } catch (error) {
    const refused = classifyRefusal(error);
    if (!refused) throw error instanceof SessionFailure ? error : new SessionFailure(
      isEngineTrap(error) ? 'trap' : 'crash', 'Workbook command failed',
      error instanceof Error ? error.message : String(error));
    status = { seq: command.seq, status: 'refused', reason: refused.reason, committed: false,
      affectedSeqs: [command.seq], ...(refused.result === undefined ? {} : {
        result: translateWorkbookSheetIds(refused.result, handle.sheetInfo().sheetIds, state.sheetIds),
      }) };
  }
  const version = handle.version();
  if (state.bases.has(command.basis.version)) {
    const revision = state.bases.get(command.basis.version)!;
    state.bases.delete(command.basis.version);
    state.bases.set(command.basis.version, revision);
  }
  state.bases.set(version, state.sheetRevision);
  if (state.bases.size > STATUS_CACHE_SIZE) state.bases.delete(state.bases.keys().next().value!);
  const selected = JSON.stringify(state.selection);
  const selection = selected !== state.publishedSelection || status.status === 'refused' || status.status === 'cancelled'
    ? structuredClone(state.selection) : undefined;
  if (status.status !== 'refused' && status.status !== 'cancelled') state.publishedSelection = selected;
  let editState: Partial<WorkbookEditState> | undefined;
  try { editState = projectEditState(handle, state); }
  catch (error) {
    throw new SessionFailure(isEngineTrap(error) ? 'trap' : 'crash',
      'Workbook command state projection failed', error instanceof Error ? error.message : String(error));
  }
  return { throughSeq: command.seq, version, statuses: [status],
    ...(selection ? { selection } : {}), ...(editState ? { editState } : {}) };
}
