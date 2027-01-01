import type { MethodPolicies } from '@betteroffice/shared/office-session';
import type { XlsxEditRequest, XlsxEditStep } from '../edits';
import { newPictureId, ownEdges, ownPictureDraft, replayPictureId } from '../pictures';
import type { FormatConventions, Proposal, StaleProposalTarget, Viewport, WorkbookCalculationContext, WorkbookHandle } from '../wasm/loader';
import type { WorkbookSession } from './client';
import type { WorkbookFrame, WorkbookWireFrame } from './methods';

export const WORKBOOK_REPLAY_MUTATORS = {
  editCell: true,
  editCells: true,
  fillRange: true,
  applyEdits: true,
  applyOps: true,
  propose: true,
  acceptProposal: true,
  rejectProposal: true,
  patchRangeStyle: true,
  setNumberFormat: true,
  applyFormat: true,
  moveChart: true,
  resizeChart: true,
  addPicture: true,
  movePicture: true,
  resizePicture: true,
  removePicture: true,
  moveRange: true,
  undo: true,
  redo: true,
  setActiveSheet: true,
} satisfies Partial<Record<keyof WorkbookHandle, true>>;

export type WorkbookReplayMethod = keyof typeof WORKBOOK_REPLAY_MUTATORS;

type DirectWriteMethod = 'editCell' | 'editCells' | 'patchRangeStyle' | 'setNumberFormat' | 'applyFormat' |
  'moveChart' | 'resizeChart' | 'addPicture' | 'movePicture' | 'resizePicture' | 'removePicture';
type WithoutLast<P extends unknown[]> = P extends [...infer Head, unknown] ? Head : P;
/** Replayed arguments; a direct write's trailing `XlsxWriteOptions` never replays. */
type WorkbookReplayArgs<K extends WorkbookReplayMethod> = K extends DirectWriteMethod
  ? WithoutLast<Required<Parameters<WorkbookHandle[K]>>> : Parameters<WorkbookHandle[K]>;

export type WorkbookReplayOp = {
  [K in WorkbookReplayMethod]: { method: K; args: WorkbookReplayArgs<K> }
}[WorkbookReplayMethod] & { calculation?: WorkbookCalculationContext; formatConventions?: FormatConventions };

export interface WorkbookReplayEnvelope {
  sequence: number;
  calculation: WorkbookCalculationContext;
  op: WorkbookReplayOp;
  staleProposal?: { cells: string[]; targets: StaleProposalTarget[] };
}

export interface WorkbookReplayReply {
  sequence: number;
  revision: number;
  version: number;
  result: ReturnType<WorkbookHandle[WorkbookReplayMethod]>;
}

export type WorkbookInternalSessionMethods = {
  beginPeerSnapshot(records: number, bytes: number): { version: string; sequence: number };
  pullPeerSnapshot(): ArrayBuffer[] | undefined;
  endPeerSnapshot(discard: boolean): void;
  attachPeer(version: string, sequence: number): void;
  detachPeer(): void;
  replay(envelope: WorkbookReplayEnvelope): WorkbookReplayReply;
  preview(viewport: Viewport, sheet: number, ops: readonly WorkbookReplayOp[]): WorkbookWireFrame;
  readProposals(): { ok: true; version: string; proposals: (Proposal & { stale: boolean })[] };
};

export const WORKBOOK_INTERNAL_SESSION_METHODS = {
  beginPeerSnapshot: true, pullPeerSnapshot: true, endPeerSnapshot: true,
  attachPeer: true, detachPeer: true, replay: true, preview: true, readProposals: true,
} as const;

export const WORKBOOK_INTERNAL_SESSION_POLICIES: MethodPolicies<WorkbookInternalSessionMethods> = {
  beginPeerSnapshot: { lane: 'interactive', reorderable: false },
  pullPeerSnapshot: { lane: 'interactive', reorderable: false },
  endPeerSnapshot: { lane: 'interactive', reorderable: false },
  preview: { lane: 'input', reorderable: false },
  readProposals: { lane: 'interactive' },
  attachPeer: { lane: 'input', reorderable: false },
  detachPeer: { lane: 'input', reorderable: false },
  replay: { lane: 'input', mutates: true, userInput: true, reorderable: false },
};

export const workbookSessionInternals = new WeakMap<WorkbookSession, {
  replay(envelope: WorkbookReplayEnvelope): Promise<WorkbookReplayReply>;
  initialVersion?: string;
  attachPeer?(version: string): Promise<void>;
  detachPeer?(): Promise<void>;
  editPeerAttached: boolean;
  cellInput?(sheet: number, row: number, col: number): Promise<string>;
  initialCalculation?: WorkbookCalculationContext | null;
  preview?(viewport: Viewport, sheet: number, ops: readonly WorkbookReplayOp[]): Promise<WorkbookFrame>;
  readProposals?(): Promise<ReturnType<WorkbookInternalSessionMethods['readProposals']>>;
}>();

function record(value: unknown): value is Record<string, unknown> {
  if (value === null || typeof value !== 'object') return false;
  const prototype = Object.getPrototypeOf(value);
  return prototype === null || prototype === Object.prototype;
}

function integer(value: unknown): value is number {
  return typeof value === 'number' && Number.isSafeInteger(value) && value >= 0;
}

function finite(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value);
}

function point(value: unknown): boolean {
  return record(value) && integer(value.row) && integer(value.col);
}

function copySource(value: unknown): boolean {
  return record(value) && typeof value.sheetId === 'string' && typeof value.a1 === 'string' &&
    Number.isInteger(value.row) && Number.isInteger(value.col);
}

function target(value: unknown): boolean {
  if (!record(value) || typeof value.sheetId !== 'string' || !record(value.range)) return false;
  return value.range.kind === 'a1' ? typeof value.range.a1 === 'string' :
    value.range.kind === 'rowCol' && point(value.range.start) && point(value.range.end);
}

function strings(value: unknown): boolean {
  return Array.isArray(value) && Array.from(value).every((item) => typeof item === 'string');
}

function matrix(value: unknown): boolean {
  return Array.isArray(value) && Array.from(value).every(strings);
}

function optionalFields(
  value: Record<string, unknown>, fields: Record<string, (field: unknown) => boolean>
): boolean {
  return Object.entries(fields).every(([key, valid]) => value[key] === undefined || valid(value[key]));
}

function strictOptionalFields(value: unknown, fields: Record<string, (field: unknown) => boolean>): boolean {
  return record(value) && Object.keys(value).every((key) => Object.prototype.hasOwnProperty.call(fields, key)) &&
    optionalFields(value, fields);
}

function oneOf(values: readonly string[]): (value: unknown) => boolean {
  return (value) => typeof value === 'string' && values.includes(value);
}

function style(value: unknown): boolean {
  return strictOptionalFields(value, {
    bold: (field) => typeof field === 'boolean',
    italic: (field) => typeof field === 'boolean',
    underline: (field) => typeof field === 'boolean',
    strikethrough: (field) => typeof field === 'boolean',
    fontFamily: (field) => typeof field === 'string',
    fontSize: finite,
    textColor: (field) => typeof field === 'string',
    fillColor: (field) => typeof field === 'string',
    border: (field) => strictOptionalFields(field, {
      preset: oneOf(['all', 'inner', 'horizontal', 'vertical', 'outer', 'left', 'top', 'right', 'bottom', 'none']),
      style: oneOf(['solid', 'dashed', 'dotted', 'double']),
      color: (color) => typeof color === 'string',
    }),
    horizontalAlignment: oneOf(['left', 'center', 'right']),
    verticalAlignment: oneOf(['top', 'middle', 'bottom']),
    textWrapping: oneOf(['overflow', 'wrap', 'clip']),
    clear: (field) => Array.isArray(field) && Array.from(field).every(oneOf([
      'bold', 'italic', 'underline', 'strikethrough', 'fontFamily', 'fontSize', 'textColor', 'fillColor',
      'borders', 'horizontalAlignment', 'verticalAlignment', 'textWrapping',
    ])),
  });
}

function numberFormat(value: unknown): boolean {
  return oneOf([
    'automatic', 'plainText', 'number', 'percent', 'scientific', 'currency', 'date', 'time',
    'increaseDecimal', 'decreaseDecimal',
  ])(value) || (record(value) && value.type === 'custom' && typeof value.pattern === 'string');
}

function guard(value: unknown): boolean {
  return record(value) && optionalFields(value, {
    formula: (field) => field === null || typeof field === 'string',
    displayText: (field) => typeof field === 'string',
    value: (field) => record(field) && (
      field.kind === 'empty' ||
      (field.kind === 'number' && finite(field.value)) ||
      (field.kind === 'text' && typeof field.value === 'string') ||
      (field.kind === 'bool' && typeof field.value === 'boolean') ||
      (field.kind === 'error' && oneOf([
        '#DIV/0!', '#N/A', '#NAME?', '#NULL!', '#NUM!', '#REF!', '#VALUE!', '#SPILL!', '#CALC!',
      ])(field.value))
    ),
  });
}

const EDIT_REQUEST_KEYS: readonly string[] = ['expectVersion', 'steps', 'source', 'history', 'calculation'];

const STRUCTURE_EDIT_OPS = new Set([
  'insertRows', 'insertColumns', 'deleteRows', 'deleteColumns',
  'addSheet', 'removeSheet', 'moveSheet', 'renameSheet',
]);

function isStructureEditOp(op: unknown): boolean {
  return typeof op === 'string' && STRUCTURE_EDIT_OPS.has(op);
}

export function findStructureEdit(request: XlsxEditRequest): XlsxEditStep | undefined {
  return Array.isArray(request?.steps)
    ? Array.prototype.find.call(request.steps, (step: XlsxEditStep) => isStructureEditOp(step?.op))
    : undefined;
}

export function hasLayoutEdit(request: XlsxEditRequest): boolean {
  return Array.isArray(request?.steps) && Array.prototype.some.call(request.steps, (step: XlsxEditStep) =>
    ['setColumnWidth', 'setRowHeight', 'setColumnsHidden', 'setRowsHidden', 'setFreezePanes',
      'mergeCells', 'unmergeCells', 'setAutoFilter', 'addTable'].includes(step?.op));
}

function editGuard(field: unknown): boolean {
  return record(field) && (field.cells !== undefined || field.sourceInputs !== undefined) && optionalFields(field, {
    cells: (rows) => Array.isArray(rows) && Array.from(rows).every((row) => Array.isArray(row) && Array.from(row).every(guard)),
    sourceInputs: matrix,
  });
}

function editRequest(value: unknown): boolean {
  if (!record(value) || typeof value.expectVersion !== 'string' || !Array.isArray(value.steps) ||
    !Object.keys(value).every((key) => EDIT_REQUEST_KEYS.includes(key))) {
    return false;
  }
  return optionalFields(value, {
    source: oneOf(['host', 'agent']),
    history: oneOf(['separate', 'none']),
    calculation: (field) => record(field) &&
      Object.keys(field).every((key) => key === 'nowSerial') &&
      optionalFields(field, { nowSerial: finite }),
  }) && Array.from(value.steps).every((step) => {
    if (!record(step)) return false;
    if (isStructureEditOp(step.op) && !optionalFields(step, { expect: editGuard })) return false;
    switch (step.op) {
      case 'insertRows':
      case 'insertColumns': return target(step.target) && typeof step.position === 'string';
      case 'deleteRows':
      case 'deleteColumns': return target(step.target);
      case 'addSheet': return (step.name === undefined || typeof step.name === 'string') &&
        (step.index === undefined || integer(step.index));
      case 'removeSheet': return typeof step.sheetId === 'string';
      case 'moveSheet': return typeof step.sheetId === 'string' && integer(step.index);
      case 'renameSheet': return typeof step.sheetId === 'string' && typeof step.name === 'string';
      case 'removeConditionalFormat':
        return typeof step.sheetId === 'string' && typeof step.ruleId === 'string' &&
          optionalFields(step, { expect: editGuard });
      case 'setDefinedName':
      case 'deleteDefinedName':
        return typeof step.name === 'string' && optionalFields(step, { expect: editGuard }) &&
          (step.scope === undefined || step.scope === null || typeof step.scope === 'string') &&
          (step.op === 'deleteDefinedName' || typeof step.refersTo === 'string' &&
            (step.hidden === undefined || step.hidden === null || typeof step.hidden === 'boolean'));
    }
    if (!target(step.target) || !optionalFields(step, { expect: editGuard })) return false;
    switch (step.op) {
      case 'setCellInputs': return matrix(step.inputs) && optionalFields(step, { copyFrom: copySource });
      case 'setCellValues': return Array.isArray(step.values) && Array.from(step.values).every(
        row => Array.isArray(row) && Array.from(row).every(cell => record(cell) && guard({ value: cell }))
      );
      case 'setFormulas': return matrix(step.formulas) && optionalFields(step, { copyFrom: copySource });
      case 'setNumberFormat': return numberFormat(step.format);
      case 'patchStyle': return style(step.patch);
      case 'applyFormat':
      case 'fillRange':
      case 'copyRange':
      case 'moveRange': return target(step.source);
      case 'setColumnWidth': return step.width === null || typeof step.width === 'number';
      case 'setRowHeight': return step.height === null || typeof step.height === 'number';
      case 'setColumnsHidden':
      case 'setRowsHidden': return typeof step.hidden === 'boolean';
      case 'setFreezePanes': return typeof step.rows === 'number' && typeof step.columns === 'number';
      case 'mergeCells': return step.across === undefined || typeof step.across === 'boolean';
      case 'unmergeCells': return true;
      case 'setAutoFilter': return typeof step.enabled === 'boolean';
      case 'addTable': return typeof step.name === 'string' &&
        (step.headerRow === undefined || typeof step.headerRow === 'boolean') &&
        (step.totalsRow === undefined || typeof step.totalsRow === 'boolean') &&
        (step.style === undefined || step.style === null || typeof step.style === 'string');
      case 'addConditionalFormat': {
        const { rule } = step;
        return record(rule) && typeof rule.type === 'string' && strings(rule.formulas) &&
          optionalFields(rule, { operator: (field) => field === null || typeof field === 'string' }) &&
          record(rule.format) && optionalFields(rule.format, {
            fontColor: (field) => field === null || typeof field === 'string',
            fill: (field) => field === null || typeof field === 'string',
            bold: (field) => field === null || typeof field === 'boolean',
            italic: (field) => field === null || typeof field === 'boolean',
          });
      }
      case 'addDataValidation': return record(step.rule) && typeof step.rule.type === 'string';
      case 'removeDataValidation': return true;
      case 'replaceText': return typeof step.query === 'string' && step.query.length > 0 &&
        typeof step.replacement === 'string' &&
        optionalFields(step, {
          entireCell: (field) => typeof field === 'boolean',
          lookIn: (field) => field === 'values' || field === 'formulas',
        }) &&
        step.expect === undefined;
      default: return false;
    }
  });
}

function capturedCellFormat(value: unknown): boolean {
  return record(value) && record(value.font) && capturedFill(value.fill) &&
    capturedBorder(value.border) && record(value.numberFormat) &&
    typeof value.numberFormat.kind === 'string' && record(value.alignment);
}

const patternTypes = new Set([
  'gray125', 'gray0625', 'mediumGray', 'darkGray', 'lightGray', 'darkHorizontal',
  'darkVertical', 'darkDown', 'darkUp', 'darkGrid', 'darkTrellis', 'lightHorizontal',
  'lightVertical', 'lightDown', 'lightUp', 'lightGrid', 'lightTrellis',
]);
const capturedBorderStyles = new Set([
  'Thin', 'Medium', 'Thick', 'Dashed', 'Dotted', 'Double', 'Hair', 'MediumDashed',
  'DashDot', 'MediumDashDot', 'DashDotDot', 'MediumDashDotDot', 'SlantDashDot',
]);

function capturedColor(value: unknown): boolean {
  if (value === 'Auto') return true;
  if (!record(value) || Object.keys(value).length !== 1) return false;
  if ('Rgb' in value) return typeof value.Rgb === 'string';
  if ('Indexed' in value) return integer(value.Indexed) && value.Indexed <= 255;
  return record(value.Theme) && integer(value.Theme.idx) && value.Theme.idx <= 255 &&
    typeof value.Theme.tint === 'number' && Number.isFinite(value.Theme.tint);
}

function optionalCapturedColor(value: unknown): boolean {
  return value === undefined || value === null || capturedColor(value);
}

function capturedFill(value: unknown): boolean {
  if (value === 'None') return true;
  if (!record(value) || Object.keys(value).length !== 1) return false;
  if ('Solid' in value) return capturedColor(value.Solid);
  const pattern = value.Pattern;
  return record(pattern) && typeof pattern.pattern === 'string' && patternTypes.has(pattern.pattern) &&
    optionalCapturedColor(pattern.fg) && optionalCapturedColor(pattern.bg);
}

function capturedEdge(value: unknown): boolean {
  return value === undefined || value === null || (record(value) &&
    typeof value.style === 'string' && capturedBorderStyles.has(value.style) && optionalCapturedColor(value.color));
}

function capturedBorder(value: unknown): boolean {
  return record(value) && ['left', 'right', 'top', 'bottom'].every((side) => capturedEdge(value[side]));
}

const dateFields = new Set(['language', 'shortDate', 'longDate', 'time', 'months', 'monthsGenitive', 'monthsShort', 'weekdays', 'weekdaysShort']);

function dateField(value: unknown): boolean {
  return typeof value === 'string' && value.length > 0 && value.length <= 80;
}

function dateNames(value: unknown, size: number): boolean {
  return value === undefined || Array.isArray(value) && value.length === size &&
    Object.keys(value).length === size && Array.from(value).every(dateField);
}

function validDates(value: unknown): boolean {
  return record(value) && Object.keys(value).every(key => dateFields.has(key)) &&
    dateField(value.language) && dateField(value.shortDate) && dateField(value.longDate) && dateField(value.time) &&
    dateNames(value.months, 12) && dateNames(value.monthsGenitive, 12) && dateNames(value.monthsShort, 12) &&
    dateNames(value.weekdays, 7) && dateNames(value.weekdaysShort, 7);
}

export function validFormatConventions(value: unknown): value is FormatConventions {
  return record(value) && typeof value.decimal === 'string' && /^[.,٫]$/u.test(value.decimal) &&
    typeof value.group === 'string' && /^[\p{Po}\p{Pf}\p{Zs}ʼ]$/u.test(value.group) && value.decimal !== value.group &&
    Object.keys(value).every(key => key === 'decimal' || key === 'group' || key === 'dates' || key === 'formulaLocale') &&
    (value.dates === undefined || validDates(value.dates)) &&
    (value.formulaLocale === undefined ||
      typeof value.formulaLocale === 'string' && /^[A-Za-z0-9-]{2,35}$/.test(value.formulaLocale));
}

const insertionIds = new WeakMap<WorkbookReplayOp, string>();

export function stampPictureOp(op: WorkbookReplayOp): WorkbookReplayOp {
  if (op.method === 'resizePicture') {
    const [sheet, picture, edges] = op.args;
    return { ...op, args: [sheet, picture, ownEdges(edges)] };
  }
  if (op.method !== 'addPicture' || 'pictureId' in op) return op;
  const pictureId = insertionIds.get(op) ?? newPictureId();
  insertionIds.set(op, pictureId);
  const args: typeof op.args = [...op.args];
  const draft = args[2];
  if (draft) args[2] = ownPictureDraft(draft);
  const stamped = { ...op, args, pictureId };
  return stamped;
}

function validOp(value: unknown): boolean {
  if (!record(value) || !Array.isArray(value.args)) return false;
  if (value.formatConventions !== undefined && (value.method !== 'editCell' || !validFormatConventions(value.formatConventions))) return false;
  const args = Array.from(value.args);
  switch (value.method) {
    case 'editCell':
      return args.length === 4 && args.slice(0, 3).every(integer) && typeof args[3] === 'string';
    case 'editCells':
      return args.length === 2 && integer(args[0]) && Array.isArray(args[1]) &&
        Array.from(args[1]).every((edit) => point(edit) && record(edit) && typeof edit.input === 'string' &&
          (edit.copyFrom === undefined || record(edit.copyFrom) && point(edit.copyFrom) &&
            (edit.copyFrom.row as number) < 1_048_576 && (edit.copyFrom.col as number) < 16_384));
    case 'applyEdits': return args.length === 1 && editRequest(args[0]);
    case 'applyOps':
      return args.length === 1 && Array.isArray(args[0]) &&
        Array.from(args[0]).every((op) => record(op) && typeof op.type === 'string');
    case 'propose':
      return args.length === 3 && typeof args[0] === 'string' &&
        (args[1] === null || typeof args[1] === 'string') && Array.isArray(args[2]) &&
        Array.from(args[2]).every((edit) => record(edit) && integer(edit.sheet) && point(edit) &&
          typeof edit.input === 'string' && optionalFields(edit, { numberFormat }));
    case 'acceptProposal':
      return args.length >= 1 && args.length <= 2 && typeof args[0] === 'string' &&
        (args[1] === undefined || (record(args[1]) && optionalFields(args[1], {
          force: (field) => typeof field === 'boolean',
        })));
    case 'rejectProposal': return args.length === 1 && typeof args[0] === 'string';
    case 'patchRangeStyle':
      return args.length === 3 && integer(args[0]) && typeof args[1] === 'string' && style(args[2]);
    case 'setNumberFormat':
      return args.length === 3 && integer(args[0]) && typeof args[1] === 'string' && numberFormat(args[2]);
    case 'applyFormat':
      return args.length === 3 && integer(args[0]) && typeof args[1] === 'string' &&
        record(args[2]) && integer(args[2].rows) && integer(args[2].columns) &&
        Array.isArray(args[2].formats) && Array.from(args[2].formats).every(capturedCellFormat);
    case 'addPicture':
      return typeof value.pictureId === 'string' && value.pictureId.trim().length > 0 && !value.pictureId.includes('#') &&
        args.length === 3 && integer(args[0]) && typeof args[1] === 'string' && record(args[2]) &&
        typeof args[2].contentType === 'string' && args[2].bytes instanceof Uint8Array &&
        strictOptionalFields(args[2], {
          contentType: field => typeof field === 'string', bytes: field => field instanceof Uint8Array,
          width: finite, height: finite, altText: field => typeof field === 'string',
        });
    case 'removePicture':
      return args.length === 2 && integer(args[0]) && typeof args[1] === 'string';
    case 'movePicture':
    case 'moveChart':
      return args.length === 4 && integer(args[0]) && typeof args[1] === 'string' &&
        args.slice(2).every(finite);
    case 'resizePicture':
    case 'resizeChart':
      return args.length === 3 && integer(args[0]) && typeof args[1] === 'string' &&
        record(args[2]) && ['left', 'top', 'right', 'bottom'].every((edge) =>
          finite((args[2] as Record<string, unknown>)[edge]));
    case 'moveRange':
      return args.length === 3 && integer(args[0]) && typeof args[1] === 'string' &&
        typeof args[2] === 'string';
    case 'fillRange':
      return args.length === 3 && integer(args[0]) && typeof args[1] === 'string' &&
        typeof args[2] === 'string';
    case 'undo':
    case 'redo': return args.length === 0;
    case 'setActiveSheet': return args.length === 1 && integer(args[0]);
    default: return false;
  }
}

export function validateWorkbookReplayEnvelope(value: unknown): asserts value is WorkbookReplayEnvelope {
  if (!record(value) || !integer(value.sequence) || value.sequence === 0 ||
    !record(value.calculation) || !finite(value.calculation.nowSerial) ||
    !integer(value.calculation.randSeed) || value.calculation.randSeed > 0xffff_ffff ||
    !validOp(value.op) || (value.staleProposal !== undefined && (
      !record(value.staleProposal) || !strings(value.staleProposal.cells) ||
      !Array.isArray(value.staleProposal.targets) ||
      !Array.from(value.staleProposal.targets).every((target) => record(target) &&
        integer(target.sheet) && integer(target.row) && integer(target.col) &&
        typeof target.sheetId === 'string' && typeof target.a1 === 'string') ||
      !record(value.op) || value.op.method !== 'acceptProposal'
    ))) {
    const error = new TypeError('Malformed workbook replay envelope');
    error.name = 'WorkbookReplayValidationError';
    throw error;
  }
}

export function workbookReplayRefused(result: unknown): boolean {
  return record(result) && result.ok === false;
}

export function applyWorkbookReplayOp(
  handle: WorkbookHandle, op: WorkbookReplayOp
): WorkbookReplayReply['result'] {
  switch (op.method) {
    case 'editCell': return op.formatConventions
      ? handle.editCell(...op.args, { formatConventions: op.formatConventions }) : handle.editCell(...op.args);
    case 'editCells': return handle.editCells(...op.args);
    case 'applyEdits': return handle.applyEdits(...op.args);
    case 'applyOps': return handle.applyOps(...op.args);
    case 'propose': return handle.propose(...op.args);
    case 'acceptProposal': return handle.acceptProposal(...op.args);
    case 'rejectProposal': return handle.rejectProposal(...op.args);
    case 'patchRangeStyle': return handle.patchRangeStyle(...op.args);
    case 'setNumberFormat': return handle.setNumberFormat(...op.args);
    case 'applyFormat': return handle.applyFormat(...op.args);
    case 'moveChart': return handle.moveChart(...op.args);
    case 'resizeChart': return handle.resizeChart(...op.args);
    case 'addPicture': {
      if (!('pictureId' in op)) throw new TypeError('Missing picture ID');
      const [sheet, at, picture] = op.args;
      const draft = { ...picture, [replayPictureId]: op.pictureId };
      return handle.addPicture(sheet, at, draft);
    }
    case 'movePicture': return handle.movePicture(...op.args);
    case 'resizePicture': return handle.resizePicture(...op.args);
    case 'removePicture': return handle.removePicture(...op.args);
    case 'moveRange': return handle.moveRange(...op.args);
    case 'fillRange': return handle.fillRange(...op.args);
    case 'undo': return handle.undo(...op.args);
    case 'redo': return handle.redo(...op.args);
    case 'setActiveSheet': return handle.setActiveSheet(...op.args);
  }
}
