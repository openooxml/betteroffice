import { initWasm, openWorkbook, type OpenWorkbookOptions, type WorkbookHandle, type XlsxCellRead } from '@betteroffice/xlsx';
import type { EngineRun } from './check-pptx.ts';
import { installed, partText } from './compare.ts';
import type { Value } from './xlsx-parts.ts';
import type { XlsxEdit } from './xlsx.ts';

export const calculation = { nowSerial: 46034.375, randSeed: 1 };

export async function openXlsx(bytes: Uint8Array, options: OpenWorkbookOptions = {}): Promise<WorkbookHandle> {
  await initWasm(installed('xlsx', 'dist/generated/xlsx_wasm_bg.wasm') as Uint8Array<ArrayBuffer>);
  return openWorkbook(bytes, { calculation, ...options });
}

export function readCell(book: WorkbookHandle, sheet: number, a1: string): XlsxCellRead {
  const catalog = book.readCells({ ranges: [] });
  if (!catalog.ok) throw new Error(catalog.failure.message);
  const read = book.readCells({ ranges: [{ sheetId: catalog.sheets[sheet].sheetId, range: { kind: 'a1', a1 } }] });
  if (!read.ok) throw new Error(read.failure.message);
  return read.ranges[0].cells[0][0];
}

export function cellValue(cell: XlsxCellRead): Value {
  if (cell.value.kind === 'empty') return '';
  return cell.value.value;
}

export async function calculate(bytes: Uint8Array, cells: [sheet: number, address: string][]): Promise<Value[]> {
  const book = await openXlsx(bytes);
  const values = cells.map(([sheet, address]) => {
    const cell = readCell(book, sheet, address);
    if (cell.value.kind === 'error') throw new Error(`${address}: ${cell.value.value}`);
    return cellValue(cell);
  });
  book.dispose();
  return values;
}

function cellsKept(before: Uint8Array, after: Uint8Array): { total: number; identical: number; changed: string[] } {
  const split = (file: Uint8Array): string[] =>
    partText(file, 'xl/worksheets/sheet1.xml').match(/<c [^>]*?(?:\/>|>[\s\S]*?<\/c>)/g) ?? [];
  const [old, next] = [split(before), new Set(split(after))];
  const changed = old.filter((cell) => !next.has(cell)).map((cell) => cell.match(/r="([A-Z]+\d+)"/)![1]);
  return { total: old.length, identical: old.length - changed.length, changed };
}

const equal = (a: Value, b: Value): boolean =>
  typeof a === 'number' && typeof b === 'number' ? Math.abs(a - b) <= 1e-9 * Math.max(1, Math.abs(b)) : a === b;

export async function checkXlsx(
  bytes: Uint8Array,
  edit: XlsxEdit,
): Promise<EngineRun & { extra: Record<string, unknown> }> {
  const book = await openXlsx(bytes);
  const catalog = book.readCells({ ranges: [] });
  if (!catalog.ok) throw new Error(catalog.failure.message);
  const addresses = Object.keys(edit.recalculated);
  const before = addresses.map((address) => readCell(book, edit.sheet, address).displayText);
  const result = book.applyEdits({
    expectVersion: catalog.version,
    calculation: { nowSerial: calculation.nowSerial },
    steps: [
      {
        op: 'setCellInputs',
        target: { sheetId: catalog.sheets[edit.sheet].sheetId, range: { kind: 'a1', a1: edit.cell } },
        inputs: [[edit.input]],
      },
    ],
  });
  const { bytes: saved, warnings } = book.saveWithWarnings();
  book.dispose();
  const again = await openXlsx(saved, { recalculate: 'stale' });
  const recalculated = addresses.map((address, index) => {
    const cell = readCell(again, edit.sheet, address);
    return {
      cell: address,
      formula: cell.formula,
      before: before[index],
      after: cell.displayText,
      expected: edit.recalculated[address],
      correct: equal(cellValue(cell), edit.recalculated[address]),
    };
  });
  const input = cellValue(readCell(again, edit.sheet, edit.cell));
  again.dispose();
  const problems = [
    result.ok ? '' : `Edit refused: ${result.failure.code}: ${result.failure.message}`,
    recalculated.every(({ correct }) => correct) ? '' : 'A recalculated cell differs from the expected value',
    ...warnings.map((warning) => `Save warning: ${JSON.stringify(warning)}`),
  ].filter(Boolean);
  return {
    saved,
    reopened: true,
    editFound: equal(input, Number(edit.input)) && recalculated.every(({ correct }) => correct),
    extra: { cells: cellsKept(bytes, saved), recalculated },
    ...(problems.length ? { problem: problems.join('; ') } : {}),
  };
}
