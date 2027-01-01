import type { CellPoint, RangeStylePatch, XlsxCellValue, XlsxEditStep, XlsxDefinedNameOp, ConditionalFormatInfo } from '@betteroffice/xlsx';
import { DocumentToolError } from './types';
import { integer, plainText, textWindow, unwrap } from './prototype';
import { address, corners, type XlsxAgentWorkbook } from './xlsx';
import { rangeExtent, renderXlsxRange } from './xlsx-render';

export interface XlsxProtectionOptions { protectedSheets?: 'refuse' | 'allow' }

export type XlsxScalar = string | number | boolean | null;
type XlsxWriteContent = { range: string } & ({ values: XlsxScalar[][] } | { formulas: string[][] });
export type XlsxWriteEdit = XlsxWriteContent & { sheet: string };
export interface XlsxGridEdit { sheet: string; axis: 'rows' | 'columns'; action: 'insert' | 'delete'; at: number; count: number }
export type XlsxSheetEdit = { action: 'add'; name: string; index?: number } | { action: 'rename'; sheet: string; name: string } | { action: 'delete'; sheet: string } | { action: 'move'; sheet: string; index: number };
export type XlsxDefinedNameEdit = { action: 'set_defined_name'; name: string; refersTo: string; sheet?: string; hidden?: boolean } | { action: 'delete_defined_name'; name: string; sheet?: string };
export interface XlsxFormatEdit { sheet: string; range: string; numberFormat?: string; bold?: boolean; italic?: boolean; fill?: string; borders?: NonNullable<RangeStylePatch['border']>; alignment?: { horizontal?: 'left' | 'center' | 'right'; vertical?: 'top' | 'middle' | 'bottom'; wrap?: 'overflow' | 'wrap' | 'clip' }; columnWidth?: number }
export interface XlsxConditionalFormatFormat { fontColor?: string; bold?: boolean; italic?: boolean; fill?: string }
export interface XlsxConditionalFormatRule { type: 'cellIs' | 'expression'; operator?: string; formulas: string[] }
export type XlsxConditionalFormatEdit = { action: 'add_conditional_format'; sheet: string; range: string; rule: XlsxConditionalFormatRule; format: XlsxConditionalFormatFormat } | { action: 'delete_conditional_format'; sheet: string; id: string };

const CELL_IS_OPERATORS = ['equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual', 'between', 'notBetween'];

export function setAutoFilter(book: XlsxAgentWorkbook, options: { version: string; sheet: string; range: string | null }) {
  book.checkVersion(options.version);
  const sheet = editable(book, options.sheet);
  if (options.range !== null) corners(options.range);
  let result;
  try {
    result = book.handle.applyOps([{ type: 'setAutoFilter', sheet: sheet.index, range: options.range }]);
  } catch (error) {
    throw new DocumentToolError('AUTO_FILTER_REFUSED', `${String(error)} Use a range outside tables that keeps existing filtered columns, or remove the filter with range null before creating a new one.`);
  }
  if (result.applied) book.invalidateCells();
  return { baseVersion: options.version, version: book.handle.version(), applied: result.applied, sheet: sheet.sheetId, autoFilter: book.handle.sheetInfoFor(sheet.index).autoFilter ?? null };
}

export function listConditionalFormats(book: XlsxAgentWorkbook, options: { sheet: string; offset?: number; limit?: number }) {
  const sheet = book.resolveSheet(options.sheet);
  const all = book.handle.conditionalFormats(sheet.index);
  const offset = integer(options.offset ?? 0, 0, Number.MAX_SAFE_INTEGER, 'offset');
  const limit = integer(options.limit ?? 30, 1, 100, 'limit');
  const items = [];
  let size = 0;
  for (const rule of all.slice(offset, offset + limit)) {
    const item = { ...rule, sheet: sheet.sheetId, range: rule.range.slice(0, 400), type: rule.type.slice(0, 80), ...(rule.operator === undefined ? {} : { operator: rule.operator.slice(0, 80) }), formulas: rule.formulas.slice(0, 2).map(formula => textWindow(formula, { length: 400 }).text), formulaCount: rule.formulas.length, truncated: rule.range.length > 400 || rule.type.length > 80 || (rule.operator?.length ?? 0) > 80 || rule.formulas.length > 2 || rule.formulas.some(formula => formula.length > 400) };
    const cost = JSON.stringify(item).length;
    if (items.length && size + cost > 12000) break;
    size += cost;
    items.push(item);
  }
  return { version: book.handle.version(), items, total: all.length, nextOffset: offset + items.length < all.length ? offset + items.length : null };
}

export function readConditionalFormatFormula(book: XlsxAgentWorkbook, options: { sheet: string; id: string; formula?: number; start?: number; length?: number }) {
  const sheet = book.resolveSheet(options.sheet);
  const rule = book.handle.conditionalFormats(sheet.index).find(item => item.id === options.id);
  if (!rule) throw new DocumentToolError('UNKNOWN_CONDITIONAL_FORMAT', 'List conditional formats again and copy a rule ID.');
  const formula = integer(options.formula ?? 0, 0, rule.formulas.length - 1, 'formula');
  const length = integer(options.length ?? 2000, 1, 2000, 'length');
  return { version: book.handle.version(), sheet: sheet.sheetId, id: rule.id, formula, ...textWindow(rule.formulas[formula], { start: options.start, length }) };
}

export function editConditionalFormats(book: XlsxAgentWorkbook, options: { version: string; edits: XlsxConditionalFormatEdit[] }) {
  book.checkVersion(options.version);
  batch(options.edits);
  const working = new Map<string, ConditionalFormatInfo[]>();
  const created = new Map<number, ConditionalFormatInfo>();
  const ops = options.edits.map((edit, index) => {
    try {
      const sheet = editable(book, edit.sheet);
      const rules = working.get(sheet.sheetId) ?? book.handle.conditionalFormats(sheet.index).slice();
      working.set(sheet.sheetId, rules);
      if (edit.action === 'delete_conditional_format') {
        const at = rules.findIndex(item => item.id === edit.id);
        if (at < 0) throw new DocumentToolError('UNKNOWN_CONDITIONAL_FORMAT', `No conditional format ${JSON.stringify(edit.id)} on this sheet. List conditional formats again.`);
        rules.splice(at, 1);
        return { type: 'removeConditionalFormat', sheet: sheet.index, id: edit.id };
      }
      if (edit.action !== 'add_conditional_format') throw new DocumentToolError('INVALID_ARGUMENT', 'Use action add_conditional_format or delete_conditional_format.');
      const bounds = corners(edit.range);
      const { rule, format } = edit;
      if (!rule || !['cellIs', 'expression'].includes(rule.type)) throw new DocumentToolError('INVALID_ARGUMENT', 'rule.type must be cellIs or expression.');
      if (rule.type === 'expression' && rule.operator !== undefined) throw new DocumentToolError('INVALID_ARGUMENT', 'expression rules take no operator.');
      if (rule.type === 'cellIs' && !CELL_IS_OPERATORS.includes(rule.operator ?? '')) throw new DocumentToolError('INVALID_ARGUMENT', `cellIs operator must be one of ${CELL_IS_OPERATORS.join(', ')}.`);
      const expected = rule.operator === 'between' || rule.operator === 'notBetween' ? 2 : 1;
      if (!Array.isArray(rule.formulas) || rule.formulas.length !== expected) throw new DocumentToolError('INVALID_ARGUMENT', `This rule needs exactly ${expected} formula${expected === 1 ? '' : 's'}.`);
      const formulas = rule.formulas.map(formula => {
        plainText(formula);
        const cleaned = formula.replace(/^=/, '').trim();
        if (!cleaned || cleaned.length > 8192) throw new DocumentToolError('INVALID_FORMULA', 'Formulas must be 1 to 8192 characters, with or without a leading =.');
        return cleaned;
      });
      for (const color of [format?.fontColor, format?.fill]) if (color !== undefined && !/^#[0-9a-f]{6}$/i.test(color)) throw new DocumentToolError('INVALID_COLOR', 'Use a color in #RRGGBB format.');
      const next = rules.reduce((max, item) => {
        const id = /^cf(\d+)$/.exec(item.id);
        return id && BigInt(id[1]) > max ? BigInt(id[1]) : max;
      }, 0n) + 1n;
      const start = address(bounds.start.row, bounds.start.col);
      const end = address(bounds.end.row, bounds.end.col);
      const item: ConditionalFormatInfo = { id: `cf${next}`, range: start === end ? start : `${start}:${end}`, type: rule.type, ...(rule.operator === undefined ? {} : { operator: rule.operator }), formulas: formulas.map(formula => formula.replace(/^=/, '').trim()), priority: rules.reduce((max, item) => Math.max(max, item.priority), 0) + 1, format: format ?? {}, editable: true };
      rules.push(item);
      created.set(index, item);
      return { type: 'addConditionalFormat', sheet: sheet.index, range: { start: bounds.start, end: bounds.end }, kind: rule.type, ...(rule.operator === undefined ? {} : { operator: rule.operator }), formulas, format: format ?? {} };
    } catch (error) { failure(error, index); }
  });
  let result;
  try { book.checkVersion(options.version); result = book.handle.applyOps(ops); } catch (error) { failure(error); }
  if (result.applied) book.invalidateCells();
  const items = options.edits.map((edit, index) => {
    const sheet = book.resolveSheet(edit.sheet);
    if (edit.action === 'delete_conditional_format') return { index, action: edit.action, sheet: sheet.sheetId, id: edit.id, deleted: true };
    return { index, action: edit.action, sheet: sheet.sheetId, ...created.get(index)! };
  });
  return { baseVersion: options.version, version: book.handle.version(), applied: result.applied, items };
}

export function batch(edits: unknown[]) {
  if (!Array.isArray(edits) || !edits.length || edits.length > 32) throw new DocumentToolError('EDIT_LIMIT', 'Supply 1 to 32 edits in a batch.');
  if (JSON.stringify(edits).length > 64000) throw new DocumentToolError('EDIT_LIMIT', 'Batch inputs must fit in 64000 characters. Split the batch and read its new version.');
}

export function resolveWriteSheets(edits: Array<XlsxWriteContent & { sheet?: string }>, sheet?: string): XlsxWriteEdit[] {
  return edits.map((edit, index) => {
    const target = edit.sheet ?? sheet;
    if (target === undefined) throw new DocumentToolError('INVALID_ARGUMENT', `edits.${index}.sheet is required when no top-level sheet is supplied.`, { failedIndex: index });
    return { ...edit, sheet: target };
  });
}

function sized(range: string, max = 1024) {
  const bounds = corners(range);
  const rows = bounds.end.row - bounds.start.row + 1;
  const columns = bounds.end.col - bounds.start.col + 1;
  if (rows * columns > max) throw new DocumentToolError('RANGE_LIMIT', `Use a range of at most ${max} cells. Split the operation into smaller ranges.`);
  return { ...bounds, rows, columns, total: rows * columns };
}

function scalar(value: XlsxScalar): XlsxCellValue {
  if (value === null) return { kind: 'empty' };
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) throw new DocumentToolError('INVALID_VALUE', 'Use a finite JSON number.');
    return { kind: 'number', value };
  }
  if (typeof value === 'boolean') return { kind: 'bool', value };
  plainText(value);
  if (value.length > 16000) throw new DocumentToolError('EDIT_LIMIT', 'Cell text must fit in 16000 characters.');
  return { kind: 'text', value };
}

export function failure(error: unknown, index?: number): never {
  if (error instanceof DocumentToolError) {
    const item = index ?? (typeof error.details?.stepIndex === 'number' ? error.details.stepIndex : undefined);
    const fix = error.code === 'overlapping-steps' ? 'Use disjoint ranges or split overlapping writes into separate calls.' : error.code === 'locked-target' ? error.message.includes('protected') ? 'Write only unlocked cells, ask the user to unprotect the sheet, or, if the user explicitly asked to change these protected cells, retry with protectedSheets:"allow".' : 'Choose editable cells outside merged followers and array formulas.' : error.code === 'stale-version' ? 'Read the range again and use its current version.' : '';
    throw new DocumentToolError(error.code, `${error.message} ${item === undefined ? '' : `Fix edits[${item}] and retry the whole batch. `}${fix} No edits were applied.`, { ...error.details, ...(item === undefined ? {} : { item }) });
  }
  throw new DocumentToolError('ENGINE_REFUSAL', `${error instanceof Error ? error.message : String(error)}. ${index === undefined ? '' : `Fix edits[${index}]. `}No edits were applied.`, index === undefined ? undefined : { item: index });
}

function editable(book: XlsxAgentWorkbook, sheet: string, protectedSheets?: XlsxProtectionOptions['protectedSheets']) {
  const target = book.resolveSheet(sheet);
  const entry = unwrap(book.handle.readCells({ ranges: [] })).sheets.find(entry => entry.sheetId === target.nativeId);
  if (!entry?.editable && !(protectedSheets === 'allow' && book.outline({ sheet }).items[0]?.kind === 'worksheet')) throw new DocumentToolError('LOCKED_SHEET', `Sheet ${target.name} is protected or is not a worksheet. Use an editable worksheet from xlsx_outline.${protectedSheets === undefined ? '' : ' Or, if the user explicitly asked to change these protected cells, retry with protectedSheets:"allow".'}`);
  return target;
}

function compactPage(page: ReturnType<XlsxAgentWorkbook['readCells']>) {
  return { ...page, cells: page.cells.map(cell => {
    const value = cell.value.kind === 'text' ? { ...cell.value, value: cell.value.value.slice(0, 120) } : cell.value;
    return { a1: cell.a1, value, formula: cell.formula?.slice(0, 120) ?? null, displayText: cell.displayText.slice(0, 120), numberFormat: cell.numberFormat.slice(0, 120), truncated: cell.truncated || cell.displayText.length > 120 || (cell.formula?.length ?? 0) > 120 || cell.value.kind === 'text' && cell.value.value.length > 120 };
  }) };
}

function calculation(book: XlsxAgentWorkbook, result: { calculation: { changed: Array<{ sheetId: string; a1: string }>; cycleCells: unknown[]; limitedCells: unknown[]; truncated: boolean } }) {
  const catalog = book.catalog();
  return { changedCells: result.calculation.changed.length, results: result.calculation.changed.slice(0, 20).map(cell => {
    const sheet = catalog.find(sheet => sheet.nativeId === cell.sheetId)!;
    return { sheet: sheet.sheetId, ...compactPage(book.readCells({ sheet: sheet.sheetId, range: cell.a1, limit: 1 })).cells[0] };
  }), cycleCells: result.calculation.cycleCells.length, limitedCells: result.calculation.limitedCells.length, truncated: result.calculation.truncated || result.calculation.changed.length > 20 };
}

function protectionRequest(book: XlsxAgentWorkbook, options: XlsxProtectionOptions) {
  book.checkProtectedSheets(options.protectedSheets);
  return options.protectedSheets === 'allow' ? { protectedSheets: 'allow' as const } : {};
}

function protectedTargets(book: XlsxAgentWorkbook, steps: XlsxEditStep[], options: XlsxProtectionOptions) {
  if (options.protectedSheets !== 'allow') return [];
  return steps.flatMap(step => {
    if (!('target' in step)) return [];
    const sheet = book.catalog().find(sheet => sheet.nativeId === step.target.sheetId)!;
    const refused = book.handle.validateEdits({ expectVersion: book.handle.version(), source: 'agent', steps: [step] });
    if (refused.ok || refused.failure.code !== 'locked-target' || !refused.failure.message.includes('protected')) return [];
    const range = step.target.range;
    const bounds = range.kind === 'a1' ? corners(range.a1) : range;
    const formats = book.handle.captureFormat(sheet.index, `${address(bounds.start.row, bounds.start.col)}:${address(bounds.end.row, bounds.end.col)}`).formats as Array<{ protection?: { locked: boolean } | null }>;
    const content = ['setCellValues', 'setFormulas', 'setCellInputs'].includes(step.op);
    return formats.flatMap((format, index) => content && format.protection?.locked === false ? [] : [`${sheet.name}!${address(bounds.start.row + Math.floor(index / (bounds.end.col - bounds.start.col + 1)), bounds.start.col + index % (bounds.end.col - bounds.start.col + 1))}`]);
  });
}

function editResult(book: XlsxAgentWorkbook, steps: XlsxEditStep[], edits: Array<{ sheet: string; range: string }>, version: string, options: XlsxProtectionOptions) {
  const protection = protectionRequest(book, options);
  const protectedCells = protectedTargets(book, steps, options);
  let result;
  try { result = unwrap(book.handle.applyEdits({ ...protection, expectVersion: version, source: 'agent', steps })); }
  catch (error) { failure(error); }
  const changed = new Set(options.protectedSheets === 'allow' ? result.receipts.flatMap(receipt => receipt.changedCells.map(cell => `${book.catalog().find(sheet => sheet.nativeId === cell.sheetId)!.name}!${cell.a1}`)) : []);
  return { ...(options.protectedSheets === 'allow' ? { protectedCells: protectedCells.filter(cell => changed.has(cell)) } : {}), version: result.version, baseVersion: result.baseVersion, applied: result.applied, items: result.receipts.map((receipt, index) => ({ index, changed: receipt.changed, changedCells: receipt.changedCells.length, ...compactPage(book.readCells({ ...edits[index], limit: Math.max(1, Math.floor(20 / edits.length)) })) })), calculation: calculation(book, result) };
}

export function writeXlsx(book: XlsxAgentWorkbook, options: { version: string; edits: Parameters<typeof resolveWriteSheets>[0] } & XlsxProtectionOptions, sheet?: string) {
  protectionRequest(book, options);
  book.checkVersion(options.version);
  batch(options.edits);
  let total = 0;
  const edits = resolveWriteSheets(options.edits, sheet).map((edit, index) => {
    try {
      const sheet = book.resolveSheet(edit.sheet);
      const bounds = sized(edit.range);
      total += bounds.total;
      if (total > 1024) throw new DocumentToolError('EDIT_LIMIT', 'A batch may write at most 1024 cells.');
      if (('values' in edit) === ('formulas' in edit)) throw new DocumentToolError('INVALID_ARGUMENT', 'Each edit must contain values or formulas, exclusively.');
      const matrix = 'values' in edit ? edit.values : edit.formulas;
      if (!Array.isArray(matrix) || matrix.length !== bounds.rows || matrix.some(row => !Array.isArray(row) || row.length !== bounds.columns)) throw new DocumentToolError('INVALID_MATRIX', `Supply exactly ${bounds.rows} rows and ${bounds.columns} columns for ${edit.range}.`);
      const target = { sheetId: sheet.nativeId, range: { kind: 'a1' as const, a1: edit.range } };
      const step: XlsxEditStep = 'values' in edit ? { op: 'setCellValues', target, values: edit.values.map(row => row.map(scalar)) } : { op: 'setFormulas', target, formulas: edit.formulas.map(row => row.map(formula => {
        plainText(formula);
        if (!formula.length || formula.length > 16000) throw new DocumentToolError('INVALID_FORMULA', 'Supply a nonempty formula of at most 16000 characters, with or without its leading =.');
        return formula.replace(/^=/, '');
      })) };
      return { step, sheet: sheet.sheetId, range: edit.range };
    } catch (error) { failure(error, index); }
  });
  return editResult(book, edits.map(edit => edit.step), edits, options.version, options);
}

export function outlineXlsx(book: XlsxAgentWorkbook, options: { offset?: number; limit?: number; sheet?: string; nameOffset?: number; tableOffset?: number }) {
  const catalog = book.catalog();
  const entries = unwrap(book.handle.readCells({ ranges: [] })).sheets;
  const offset = integer(options.offset ?? 0, 0, Number.MAX_SAFE_INTEGER, 'offset');
  const limit = integer(options.limit ?? 10, 1, 100, 'limit');
  const selected = options.sheet ? [book.resolveSheet(options.sheet)] : catalog;
  const nameOffset = integer(options.nameOffset ?? 0, 0, Number.MAX_SAFE_INTEGER, 'nameOffset');
  const tableOffset = integer(options.tableOffset ?? 0, 0, Number.MAX_SAFE_INTEGER, 'tableOffset');
  const names = unwrap(book.handle.exportStructured({ scope: [{ sheet: 0, range: 'A1' }], includeHiddenSheets: true, includeHiddenNames: true, maxCells: 1, maxBytes: 64000 })).content;
  const items = [];
  let size = 0;
  for (const sheet of selected.slice(offset, offset + limit)) {
    const read = unwrap(book.handle.exportStructured({ scope: [{ sheet: sheet.index }], includeHiddenSheets: true, includeHiddenRows: true, includeHiddenColumns: true, includeDefinedNames: false, maxCells: 1, maxBytes: 64000 })).content.sheets[0];
    const bounds = read.usedRange ? corners(read.usedRange) : null;
    const info = book.handle.sheetInfoFor(sheet.index);
    const item = { sheetId: sheet.sheetId, autoFilter: info.autoFilter ?? null, name: sheet.name, index: sheet.index, kind: read.kind, editable: entries.find(entry => entry.sheetId === sheet.nativeId)?.editable ?? false, visibility: read.visibility, usedRange: read.usedRange, dimensions: { rows: bounds ? bounds.end.row + 1 : 0, columns: bounds ? bounds.end.col + 1 : 0, width: info.contentWidth, height: info.contentHeight }, tables: read.tables.slice(tableOffset, tableOffset + 10).map(table => ({ id: table.id, name: table.name.slice(0, 120), range: table.anchor.kind === 'range' ? table.anchor.a1 : null, headerRows: table.headerRows, totalsRows: table.totalsRows, columns: table.columns.slice(0, 10).map(column => column.slice(0, 100)), columnCount: table.columns.length })), tableCount: read.tables.length, metadataTruncated: read.truncated && read.cells.length === 0, nextTableOffset: tableOffset + 10 < read.tables.length ? tableOffset + 10 : null };
    const cost = JSON.stringify(item).length;
    if (items.length && size + cost > 12000) break;
    size += cost;
    items.push(item);
  }
  return { version: book.handle.version(), items, total: selected.length, nextOffset: offset + items.length < selected.length ? offset + items.length : null, definedNames: names.definedNames.slice(nameOffset, nameOffset + 10).map(name => ({ id: name.id, name: name.name.slice(0, 120), formula: name.formula.slice(0, 400), truncated: name.formula.length > 400, hidden: name.hidden, sheet: name.localSheet ? catalog.find(sheet => sheet.index === name.localSheet!.index)?.sheetId : null })), definedNameCount: names.definedNames.length, nextNameOffset: nameOffset + 10 < names.definedNames.length ? nameOffset + 10 : null, metadataTruncated: names.truncated && names.sheets.length === 0 };
}

export function editXlsxGrid(book: XlsxAgentWorkbook, options: { version: string; edits: XlsxGridEdit[] }) {
  book.checkVersion(options.version);
  batch(options.edits);
  const ops = options.edits.map((edit, index) => {
    try {
      const sheet = editable(book, edit.sheet);
      const max = edit.axis === 'rows' ? 1048576 : 16384;
      integer(edit.at, 1, max, 'at');
      integer(edit.count, 1, Math.min(10000, max - edit.at + 1), 'count');
      if (!['rows', 'columns'].includes(edit.axis) || !['insert', 'delete'].includes(edit.action)) throw new DocumentToolError('INVALID_ARGUMENT', 'Use axis rows or columns and action insert or delete.');
      return { type: `${edit.action}${edit.axis === 'rows' ? 'Rows' : 'Cols'}`, sheet: sheet.index, at: edit.at - 1, count: edit.count };
    } catch (error) { failure(error, index); }
  });
  let result;
  try { book.checkVersion(options.version); result = book.handle.applyOps(ops); } catch (error) { failure(error); }
  if (result.applied) book.invalidateCells();
  return { baseVersion: options.version, version: book.handle.version(), applied: result.applied, items: options.edits.map((edit, index) => ({ index, ...edit, changed: result.applied })), calculation: { changedCells: result.changed?.length ?? 0, limitedCells: result.limitedCells?.length ?? 0 } };
}

function sheetName(name: string, names: string[], except?: string) {
  plainText(name);
  if (!name.length || name.length > 31 || /[\\/\[\]:*?]/.test(name) || name.startsWith("'") || name.endsWith("'")) throw new DocumentToolError('INVALID_SHEET_NAME', 'Use 1 to 31 characters without \\, /, [, ], :, *, ?, or a leading/trailing apostrophe.');
  if (names.some(existing => existing !== except && existing.toLowerCase() === name.toLowerCase())) throw new DocumentToolError('DUPLICATE_SHEET_NAME', `Name ${JSON.stringify(name)} already exists. Choose a different name. Valid names: ${names.slice(0, 30).join(', ')}.`);
}

export function editXlsxSheets(book: XlsxAgentWorkbook, options: { version: string; edits: XlsxSheetEdit[] }) {
  book.checkVersion(options.version);
  batch(options.edits);
  const working: Array<{ sheetId: string; name: string }> = book.catalog().map(({ sheetId, name }) => ({ sheetId, name }));
  const items: Array<Record<string, unknown>> = [];
  const ops = options.edits.map((edit, index) => {
    try {
      if (edit.action === 'add') {
        sheetName(edit.name, working.map(sheet => sheet.name));
        const at = integer(edit.index ?? working.length, 0, working.length, 'index');
        working.splice(at, 0, { sheetId: `added:${index}`, name: edit.name });
        items.push({ index, action: edit.action, sheet: `added:${index}`, name: edit.name, position: at });
        return { type: 'addSheet', index: at, name: edit.name };
      }
      const byId = working.findIndex(sheet => sheet.sheetId === edit.sheet);
      const at = byId >= 0 ? byId : working.findIndex(sheet => sheet.name === edit.sheet);
      if (at < 0) throw new DocumentToolError('UNKNOWN_SHEET', `Use a current sheetId or name. Valid sheets: ${working.slice(0, 30).map(sheet => `${sheet.sheetId} (${sheet.name})`).join(', ')}.`);
      const target = working[at];
      if (edit.action === 'rename') {
        sheetName(edit.name, working.map(sheet => sheet.name), target.name);
        items.push({ index, action: edit.action, sheet: target.sheetId, before: target.name, name: edit.name, changed: target.name !== edit.name });
        target.name = edit.name;
        return { type: 'renameSheet', sheet: at, name: edit.name };
      }
      if (edit.action === 'delete') {
        if (working.length === 1) throw new DocumentToolError('LAST_SHEET', 'Keep at least one sheet. Add a new sheet before deleting the last sheet.');
        working.splice(at, 1);
        items.push({ index, action: edit.action, sheet: target.sheetId, name: target.name });
        return { type: 'removeSheet', index: at };
      }
      if (edit.action !== 'move') throw new DocumentToolError('INVALID_ARGUMENT', 'Use action add, rename, delete, or move.');
      const to = integer(edit.index, 0, working.length - 1, 'index');
      working.splice(at, 1);
      working.splice(to, 0, target);
      items.push({ index, action: edit.action, sheet: target.sheetId, from: at, position: to, changed: at !== to });
      return { type: 'moveSheet', from: at, to };
    } catch (error) { failure(error, index); }
  });
  let result;
  try { book.checkVersion(options.version); result = book.handle.applyOps(ops); } catch (error) { failure(error); }
  const assigned = book.adoptSheets(working);
  const catalog = book.catalog();
  if (result.applied) book.invalidateCells();
  return { baseVersion: options.version, version: book.handle.version(), applied: result.applied, items: items.map(item => ({ changed: true, ...item, ...(typeof item.sheet === 'string' && item.sheet.startsWith('added:') ? { sheet: assigned.get(item.sheet) ?? null, deletedInBatch: !assigned.has(item.sheet) } : {}) })), sheets: catalog.slice(0, 100).map(({ sheetId, name, index }) => ({ sheetId, name, index })), sheetCount: catalog.length };
}

export function listXlsxDefinedNames(book: XlsxAgentWorkbook, options: { sheet?: string; offset?: number; limit?: number }) {
  const scope = options.sheet === undefined ? undefined : book.resolveSheet(options.sheet).index;
  const page = book.handle.listDefinedNames({ scope, offset: integer(options.offset ?? 0, 0, Number.MAX_SAFE_INTEGER, 'offset'), limit: integer(options.limit ?? 100, 1, 100, 'limit') });
  const catalog = book.catalog();
  return { ...page, items: page.items.map(name => ({ ...name, sheet: name.scope === null ? null : catalog.find(sheet => sheet.index === name.scope)?.sheetId ?? null })) };
}

export function editXlsxDefinedNames(book: XlsxAgentWorkbook, options: { version: string; edits: XlsxDefinedNameEdit[] }) {
  book.checkVersion(options.version);
  batch(options.edits);
  const ops: XlsxDefinedNameOp[] = options.edits.map((edit, index) => {
    try {
      plainText(edit.name);
      const scope = edit.sheet === undefined ? null : book.resolveSheet(edit.sheet).index;
      if (edit.action === 'delete_defined_name') return { type: 'deleteDefinedName', name: edit.name, scope };
      if (edit.action !== 'set_defined_name') throw new DocumentToolError('INVALID_ARGUMENT', 'Use action set_defined_name or delete_defined_name.');
      plainText(edit.refersTo);
      return { type: 'setDefinedName', name: edit.name, refers_to: edit.refersTo.replace(/^=/, ''), scope, hidden: edit.hidden };
    } catch (error) { failure(error, index); }
  });
  let result;
  try { book.checkVersion(options.version); result = book.handle.applyOps(ops); } catch (error) { failure(error); }
  if (result.applied) book.invalidateCells();
  return { baseVersion: options.version, version: book.handle.version(), applied: result.applied, items: options.edits.map((edit, index) => ({ index, ...edit })), calculation: { changedCells: result.changed?.length ?? 0, limitedCells: result.limitedCells?.length ?? 0 } };
}

export function applyXlsxFormatting(book: XlsxAgentWorkbook, options: { version: string; edits: XlsxFormatEdit[] } & XlsxProtectionOptions) {
  book.checkVersion(options.version);
  const protection = protectionRequest(book, options);
  batch(options.edits);
  let total = 0;
  const targets = options.edits.map((edit, index) => {
    try {
      const sheet = editable(book, edit.sheet, options.protectedSheets ?? 'refuse');
      const bounds = sized(edit.range);
      total += bounds.total;
      if (total > 1024) throw new DocumentToolError('EDIT_LIMIT', 'A formatting batch may cover at most 1024 cells.');
      const patch: RangeStylePatch = { ...(edit.bold === undefined ? {} : { bold: edit.bold }), ...(edit.italic === undefined ? {} : { italic: edit.italic }), ...(edit.fill === undefined ? {} : { fillColor: edit.fill }), ...(edit.borders === undefined ? {} : { border: edit.borders }), ...(edit.alignment?.horizontal === undefined ? {} : { horizontalAlignment: edit.alignment.horizontal }), ...(edit.alignment?.vertical === undefined ? {} : { verticalAlignment: edit.alignment.vertical }), ...(edit.alignment?.wrap === undefined ? {} : { textWrapping: edit.alignment.wrap }) };
      for (const color of [edit.fill, edit.borders?.color]) if (color !== undefined && !/^#[0-9a-f]{6}$/i.test(color)) throw new DocumentToolError('INVALID_COLOR', 'Use a color in #RRGGBB format.');
      const target = { sheetId: sheet.nativeId, range: { kind: 'a1' as const, a1: edit.range } };
      const ops: unknown[] = [];
      const guard: XlsxEditStep = { op: 'patchStyle', target, patch };
      unwrap(book.handle.validateEdits({ ...protection, expectVersion: options.version, source: 'agent', steps: [guard] }));
      const rawRange = { start: bounds.start, end: bounds.end };
      if (Object.keys(patch).length) ops.push({ type: 'patchRangeStyle', sheet: sheet.index, range: rawRange, patch });
      if (edit.numberFormat !== undefined) {
        plainText(edit.numberFormat);
        if (!edit.numberFormat.length || edit.numberFormat.length > 200) throw new DocumentToolError('INVALID_FORMAT', 'Use a number format pattern of 1 to 200 characters, such as 0.00 or yyyy-mm-dd.');
        const format = { type: 'custom' as const, pattern: edit.numberFormat };
        unwrap(book.handle.validateEdits({ ...protection, expectVersion: options.version, source: 'agent', steps: [{ op: 'setNumberFormat', target, format }] }));
        ops.push({ type: 'setRangeNumberFormat', sheet: sheet.index, range: rawRange, format });
      }
      if (edit.columnWidth !== undefined) {
        if (!Number.isFinite(edit.columnWidth) || edit.columnWidth < 1 || edit.columnWidth > 255) throw new DocumentToolError('INVALID_WIDTH', 'Use columnWidth from 1 to 255 Excel character units.');
        for (let col = bounds.start.col; col <= bounds.end.col; col++) ops.push({ type: 'setColWidth', sheet: sheet.index, col, width: edit.columnWidth });
      }
      if (!ops.length) throw new DocumentToolError('EMPTY_FORMAT', 'Supply numberFormat, bold, italic, fill, borders, alignment, or columnWidth.');
      const protectedCells = protectedTargets(book, [guard], options);
      return { protectedCells, sheet, range: edit.range, ops, before: book.handle.captureFormat(sheet.index, edit.range), widthsBefore: Array.from({ length: bounds.columns }, (_, col) => book.handle.cellRect(sheet.index, bounds.start.row, bounds.start.col + col).w), bounds };
    } catch (error) { failure(error, index); }
  });
  let result;
  try { book.checkVersion(options.version); result = book.handle.applyOps(targets.flatMap(target => target.ops)); } catch (error) { failure(error); }
  const protectedCells = options.protectedSheets === 'allow' ? [...new Set(targets.flatMap(target => {
    const after = book.handle.captureFormat(target.sheet.index, target.range);
    const candidates = new Set(target.protectedCells);
    return target.before.formats.flatMap((format, index) => {
      const col = index % target.bounds.columns;
      const row = Math.floor(index / target.bounds.columns);
      const cell = `${target.sheet.name}!${address(target.bounds.start.row + row, target.bounds.start.col + col)}`;
      const changed = JSON.stringify(format) !== JSON.stringify(after.formats[index]) || target.widthsBefore[col] !== book.handle.cellRect(target.sheet.index, target.bounds.start.row, target.bounds.start.col + col).w;
      return candidates.has(cell) && changed ? [cell] : [];
    });
  }))] : [];
  return { ...(options.protectedSheets === 'allow' ? { protectedCells } : {}), baseVersion: options.version, version: book.handle.version(), applied: result.applied, items: targets.map((target, index) => ({ index, changed: JSON.stringify(target.before) !== JSON.stringify(book.handle.captureFormat(target.sheet.index, target.range)) || target.widthsBefore.some((width, col) => width !== book.handle.cellRect(target.sheet.index, target.bounds.start.row, target.bounds.start.col + col).w), formatting: book.handle.selectionFormatting(target.sheet.index, target.range), ...(options.edits[index].columnWidth === undefined ? {} : { columnWidth: options.edits[index].columnWidth }), ...compactPage(book.readCells({ sheet: target.sheet.sheetId, range: target.range, limit: Math.max(1, Math.floor(20 / targets.length)) })) })) };
}

export function findXlsx(book: XlsxAgentWorkbook, options: { query: string; sheet?: string; range?: string; caseSensitive?: boolean; offset?: number; limit?: number; replacement?: string; version?: string } & XlsxProtectionOptions) {
  protectionRequest(book, options);
  book.catalog();
  plainText(options.query);
  if (!options.query.length || options.query.length > 1000) throw new DocumentToolError('INVALID_QUERY', 'Use a literal query of 1 to 1000 characters.');
  if (options.range && !options.sheet) throw new DocumentToolError('INVALID_ARGUMENT', 'Supply sheet when filtering by range.');
  const sheet = options.sheet ? book.resolveSheet(options.sheet) : undefined;
  const bounds = options.range ? corners(options.range) : undefined;
  const hits = book.handle.searchText(options.query, { caseSensitive: options.caseSensitive ?? false, limit: 10000 });
  const matches = hits.filter(hit => (!sheet || hit.sheet === sheet.index) && (!bounds || hit.row >= bounds.start.row && hit.row <= bounds.end.row && hit.col >= bounds.start.col && hit.col <= bounds.end.col));
  const offset = integer(options.offset ?? 0, 0, Number.MAX_SAFE_INTEGER, 'offset');
  const limit = integer(options.limit ?? 20, 1, 100, 'limit');
  const catalog = book.catalog();
  const page = [];
  let size = 0;
  for (const hit of matches.slice(offset, offset + limit)) {
    const item = { sheet: catalog[hit.sheet].sheetId, a1: hit.a1, text: hit.text.slice(0, 400), truncated: hit.text.length > 400 };
    const cost = JSON.stringify(item).length;
    if (page.length && size + cost > 16000) break;
    size += cost;
    page.push(item);
  }
  if (options.replacement === undefined) return { version: book.handle.version(), matches: page, total: matches.length, nextOffset: offset + page.length < matches.length ? offset + page.length : null, truncated: hits.length === 10000 };
  if (!options.version) throw new DocumentToolError('VERSION_REQUIRED', 'Find first, then supply its version to replace.');
  book.checkVersion(options.version);
  plainText(options.replacement);
  if (options.replacement.length > 16000) throw new DocumentToolError('EDIT_LIMIT', 'replacement must fit in 16000 characters.');
  if (hits.length === 10000 || matches.length > 32) throw new DocumentToolError('REPLACE_LIMIT', 'Narrow sheet/range/query to at most 32 matching cells, then replace. Replacement always covers every match in that scope.');
  const expression = new RegExp(options.query.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), options.caseSensitive ? 'g' : 'gi');
  const edits: XlsxWriteEdit[] = matches.map(hit => {
    const target = catalog[hit.sheet];
    const cell = unwrap(book.handle.readCells({ ranges: [{ sheetId: target.nativeId, range: { kind: 'a1', a1: hit.a1 } }] })).ranges[0].cells[0][0];
    if (cell.formula || cell.value.kind !== 'text') throw new DocumentToolError('REPLACE_VALUE', `Cell ${target.name}!${hit.a1} is a formula or a non-text value. Narrow the scope to text cells or use xlsx_write_range to replace it explicitly. No edits were applied.`);
    return { sheet: target.sheetId, range: hit.a1, values: [[cell.value.value.replace(expression, () => options.replacement!)]] };
  });
  if (!edits.length) return { ...(options.protectedSheets === 'allow' ? { protectedCells: [] } : {}), baseVersion: options.version, version: book.handle.version(), applied: false, items: [], replacedCells: 0 };
  return { ...writeXlsx(book, { version: options.version, edits, protectedSheets: options.protectedSheets }), replacedCells: edits.length };
}

function compare(a: XlsxCellValue, b: XlsxCellValue) {
  if (a.kind === 'empty' || b.kind === 'empty') return a.kind === b.kind ? 0 : a.kind === 'empty' ? 1 : -1;
  const rank = { number: 0, text: 1, bool: 2, error: 3 };
  if (a.kind !== b.kind) return rank[a.kind] - rank[b.kind];
  if (a.kind === 'number' && b.kind === 'number') return a.value - b.value;
  return String(a.value).toLowerCase().localeCompare(String(b.value).toLowerCase(), 'en');
}

function cellShapedNames(book: XlsxAgentWorkbook, sheet: number) {
  const names = new Set<string>();
  for (let offset: number | null = 0; offset !== null;) {
    const page = book.handle.listDefinedNames({ offset });
    for (const item of page.items) {
      if (item.scope !== null && item.scope !== sheet) continue;
      const name = item.name.toUpperCase();
      const match = /^([A-Z]{1,3})(\d+)$/.exec(name);
      if (match && (match[1].length < 3 || match[1] <= 'XFD') && Number(match[2]) >= 1 && Number(match[2]) <= 1048576) names.add(name);
    }
    offset = page.nextOffset;
  }
  return names;
}

function formulaMoveIssue(formula: string, names: Set<string>, changed: boolean) {
  const external = changed && formula.includes('[');
  if (!external && !names.size) return;
  const tokens = /"(?:[^"]|"")*"|'(?:[^']|'')*'!?|\[|[\p{L}\p{N}_.$\\]+/gu;
  const qualifier = /(?<![\p{L}\p{N}_.$\\\]])\[(?:'[\s\S]|[^'\[\]])+\][\p{L}\p{N}_.]*(?::[\p{L}\p{N}_.]+)?!/uy;
  const externalIssue = 'It refers to an external workbook. Exclude the cell from the sort or replace the formula with a value.';
  for (let match; (match = tokens.exec(formula));) {
    const [token] = match;
    if (external && token.startsWith("'") && token.endsWith('!') && /\[[^\[\]]+\]/u.test(token)) return externalIssue;
    if (token === '[') {
      qualifier.lastIndex = match.index;
      if (external && qualifier.test(formula)) return externalIssue;
      let end = tokens.lastIndex;
      for (let depth = 1; end < formula.length && depth; end++) {
        if (formula[end] === "'") end++;
        else if (formula[end] === '[') depth++;
        else if (formula[end] === ']') depth--;
      }
      tokens.lastIndex = end;
    } else {
      const name = token.toUpperCase();
      if (names.has(name) && !/^[!\[(]/u.test(formula.slice(tokens.lastIndex).trimStart())) return `It uses the ambiguous defined name ${name}. Rename the name or exclude the cell from the sort.`;
    }
  }
}

export function sortXlsx(book: XlsxAgentWorkbook, options: { version: string; sheet: string; range: string; keys: Array<{ column: string; order: 'asc' | 'desc' }>; header?: boolean } & XlsxProtectionOptions) {
  book.checkVersion(options.version);
  const protection = protectionRequest(book, options);
  const sheet = editable(book, options.sheet, options.protectedSheets ?? 'refuse');
  const bounds = sized(options.range);
  if (!Array.isArray(options.keys) || !options.keys.length || options.keys.length > 8) throw new DocumentToolError('INVALID_SORT', 'Supply 1 to 8 keys with column letters and order asc or desc.');
  const keys = options.keys.map(key => {
    if (!/^[A-Z]{1,3}$/i.test(key.column) || !['asc', 'desc'].includes(key.order)) throw new DocumentToolError('INVALID_SORT', 'Use column letters such as B and order asc or desc.');
    const col = corners(`${key.column}1`).start.col;
    if (col < bounds.start.col || col > bounds.end.col) throw new DocumentToolError('INVALID_SORT', `Sort column ${key.column} must be inside ${options.range}.`);
    return { col: col - bounds.start.col, order: key.order };
  });
  if (book.handle.mergedRanges(sheet.index, options.range).length) throw new DocumentToolError('MERGED_SORT', 'Sort a range without merged cells.');
  const target = { sheetId: sheet.nativeId, range: { kind: 'a1' as const, a1: options.range } };
  const rows = unwrap(book.handle.readCells({ ranges: [target] })).ranges[0].cells;
  const cells = book.handle.rangeCells(sheet.index, options.range);
  const inputs = cells.map(row => row.map(cell => cell.input));
  const contentStep: XlsxEditStep = { op: 'setCellInputs', target, inputs };
  const validation = book.handle.validateEdits({ ...protection, expectVersion: book.handle.version(), source: 'agent', steps: [contentStep] });
  if (!validation.ok && validation.failure.code === 'locked-target' && validation.failure.message.endsWith(' is filled by an array formula')) throw new DocumentToolError('INVALID_SORT', `${validation.failure.message}. Choose a sort range outside the array formula.`);
  unwrap(validation);
  const protectedCells = [...new Set(protectedTargets(book, [contentStep, { op: 'patchStyle', target, patch: {} }], options))];
  const start = options.header ? 1 : 0;
  const order = Array.from({ length: rows.length - start }, (_, index) => index + start).sort((a, b) => {
    for (const key of keys) {
      const av = rows[a][key.col].value;
      const bv = rows[b][key.col].value;
      const cmp = compare(av, bv);
      if (cmp) return av.kind === 'empty' || bv.kind === 'empty' || key.order === 'asc' ? cmp : -cmp;
    }
    return a - b;
  });
  const sourceRow = (dest: number) => dest < start ? dest : order[dest - start];
  if (order.some((source, index) => source !== index + start && cells[source].some(cell => cell.isPicture))) throw new DocumentToolError('INVALID_SORT', 'Cells with pictures stay where they are.');
  const moves: { formula: string; from: CellPoint; to: CellPoint }[] = [];
  const sortedCells = rows.map((_, dest) => {
    const source = sourceRow(dest);
    return rows[source].map(({ value, formula }, col) => {
      if (source !== dest && formula !== null) moves.push({ formula, from: { row: bounds.start.row + source, col: bounds.start.col + col }, to: { row: bounds.start.row + dest, col: bounds.start.col + col } });
      return { value, formula };
    });
  });
  if (moves.length) {
    moves.sort((a, b) => a.from.row - b.from.row || a.from.col - b.from.col);
    const status = book.handle.calculationStatus();
    const unresolved = new Set([...status.limitedCells, ...(status.unevaluatedCells ?? []).map(cell => cell.address)]);
    const active = sheet.index === book.handle.sheetInfo().activeSheet;
    const names = cellShapedNames(book, sheet.index);
    let translations;
    try { translations = book.translateFormulas(moves); } catch (error) {
      if (error instanceof DocumentToolError) throw error;
      const { from } = moves[0];
      throw new DocumentToolError('INVALID_SORT', `Cannot translate the formula at ${address(from.row, from.col)}. Open the workbook with openXlsx or exclude the cell from the sort.`);
    }
    for (const [index, { formula, from, to }] of moves.entries()) {
      const cell = address(from.row, from.col);
      if (formula === '') throw new DocumentToolError('INVALID_SORT', `Cannot move the formula at ${cell}. It is a what-if data table. Exclude the cell from the sort.`);
      if (unresolved.has(`${sheet.name}!${cell}`) || (active && unresolved.has(cell))) throw new DocumentToolError('INVALID_SORT', `Cannot move the formula at ${cell}. The calculation engine did not evaluate it. Exclude the cell from the sort or replace the formula with a value.`);
      const result = translations[index];
      const issue = formulaMoveIssue(formula, names, result.ok && result.formula !== formula);
      if (issue) throw new DocumentToolError('INVALID_SORT', `Cannot move the formula at ${cell}. ${issue}`);
      if (!result.ok) throw new DocumentToolError('INVALID_SORT', `Cannot move the formula at ${cell}. ${result.error} Exclude the cell from the sort or replace the formula with a value.`);
      if (result.formula.length > 8192 && [...result.formula].length > 8192) throw new DocumentToolError('INVALID_SORT', `Cannot move the formula at ${cell}. The translated formula exceeds 8192 characters. Exclude the cell from the sort or shorten the formula.`);
      sortedCells[to.row - bounds.start.row][to.col - bounds.start.col].formula = result.formula;
    }
  }
  const captured = book.handle.captureFormat(sheet.index, options.range);
  const ops: unknown[] = [];
  for (let dest = start; dest < rows.length; dest++) {
    if (sourceRow(dest) === dest) continue;
    for (let col = 0; col < bounds.columns; col++) {
      ops.push({ type: 'setCell', sheet: sheet.index, at: { row: bounds.start.row + dest, col: bounds.start.col + col }, cell: sortedCells[dest][col] });
    }
  }
  const reorderFormats = <T>(formats: readonly T[]): T[] => Array.from({ length: rows.length }, (_, dest) => {
    const source = sourceRow(dest);
    return formats.slice(source * bounds.columns, (source + 1) * bounds.columns);
  }).flat();
  const protectionAt = (formats: unknown[], index: number) => JSON.stringify((formats[index] as Record<string, unknown>).protection ?? null);
  const movedFormats = reorderFormats(captured.formats);
  // A moved style that lands on other protection is derived from its source style, keeping the source XML.
  const sortedFormats = options.protectedSheets === 'allow' ? {
    rows: captured.rows,
    columns: captured.columns,
    formats: movedFormats.map((format, index) => ({ ...(format as Record<string, unknown>), protection: (captured.formats[index] as Record<string, unknown>).protection ?? null })),
    ...(captured.sourceStyles && { sourceStyles: reorderFormats(captured.sourceStyles) }),
    ...(captured.sourceFormats && { sourceFormats: reorderFormats(captured.sourceFormats).map((source, index) => {
      const preserved = source as { source_xf?: number; derived_from?: number };
      const base = preserved.derived_from ?? preserved.source_xf;
      return protectionAt(movedFormats, index) === protectionAt(captured.formats, index) || base === undefined ? source : { ...preserved, derived_from: base };
    }) }),
  } : {
    ...captured,
    formats: reorderFormats(captured.formats),
    ...(captured.sourceStyles && { sourceStyles: reorderFormats(captured.sourceStyles) }),
    ...(captured.sourceFormats && { sourceFormats: reorderFormats(captured.sourceFormats) }),
  };
  if (ops.length) ops.push({ type: 'applyRangeFormat', sheet: sheet.index, range: { start: bounds.start, end: bounds.end }, format: sortedFormats });
  let result;
  try { book.checkVersion(options.version); result = book.handle.applyOps(ops); } catch (error) { failure(error); }
  const version = book.handle.version();
  let truncated = order.length > 100;
  let results: ReturnType<XlsxAgentWorkbook['readCells']> = { version, sheet: sheet.sheetId, range: `${address(bounds.start.row, bounds.start.col)}:${address(bounds.end.row, bounds.end.col)}`, cells: [], total: bounds.total, nextOffset: 0 };
  let changedProtectedCells: string[] = [];
  try {
    results = book.readCells({ sheet: sheet.sheetId, range: options.range, limit: 20 });
    if (result.applied && protectedCells.length) {
      const read = book.handle.readCells({ ranges: [target] });
      if (!read.ok) truncated = true;
      else {
        const afterCells = read.ranges[0].cells;
        const afterFormats = book.handle.captureFormat(sheet.index, options.range).formats;
        changedProtectedCells = protectedCells.filter(cell => {
          const at = corners(cell.slice(cell.lastIndexOf('!') + 1)).start;
          const dest = at.row - bounds.start.row;
          const col = at.col - bounds.start.col;
          const before = rows[dest][col];
          const after = afterCells[dest][col];
          return before.formula !== after.formula || JSON.stringify(before.value) !== JSON.stringify(after.value) || JSON.stringify(captured.formats[dest * bounds.columns + col]) !== JSON.stringify(afterFormats[dest * bounds.columns + col]);
        });
      }
    }
  } catch { truncated = true; }
  return { ...(options.protectedSheets === 'allow' ? { protectedCells: changedProtectedCells } : {}), baseVersion: options.version, version, applied: result.applied, sheet: sheet.sheetId, range: options.range, rows: order.slice(0, 100).map((source, index) => ({ from: bounds.start.row + source + 1, to: bounds.start.row + start + index + 1 })), rowCount: order.length, truncated, formulaPolicy: 'Formulas move with their rows as they do on paste, shifting relative row references and preserving $-anchored rows.', results };
}

export async function previewXlsx(book: XlsxAgentWorkbook, options: { sheet: string; range: string; scale?: number }) {
  const sheet = book.resolveSheet(options.sheet);
  sized(options.range, 10000);
  const scale = options.scale ?? 1;
  if (!Number.isFinite(scale) || scale < 0.25 || scale > 3) throw new DocumentToolError('INVALID_SCALE', 'Use scale from 0.25 to 3.');
  const bounds = corners(options.range);
  const first = book.handle.cellRect(sheet.index, bounds.start.row, bounds.start.col);
  const last = book.handle.cellRect(sheet.index, bounds.end.row, bounds.end.col);
  const extent = rangeExtent(first, last, scale);
  const width = extent.pixelWidth;
  const height = extent.pixelHeight;
  if (![width, height].every(n => Number.isSafeInteger(n) && n > 0) || width * height > 16000000) throw new DocumentToolError('PREVIEW_LIMIT', 'Preview exceeds 16 megapixels. Select a smaller range or lower scale.');
  const version = book.handle.version();
  const png = await book.handle.renderPng({ sheet: sheet.index, range: options.range }, { scale }).catch((error: unknown) => {
    if ((error as { code?: unknown } | null)?.code !== 'canvas-unavailable') throw error;
    return renderXlsxRange(book.handle, sheet.index, options.range, { x: first.x, y: first.y, width: extent.width, height: extent.height }, scale);
  });
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength);
  return { png, version, sheet: sheet.sheetId, range: options.range, width: view.getUint32(16), height: view.getUint32(20), warnings: [] as string[] };
}
