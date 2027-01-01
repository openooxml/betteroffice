import type { XlsxEditStep } from '../../packages/xlsx/src/edits';
import type { WorkbookHandle } from '../../packages/xlsx/src/wasm/loader';

type CopyRange = Extract<XlsxEditStep, { op: 'copyRange' }>;
type PasteWorkbook = Pick<WorkbookHandle, 'cell' | 'mergedRanges' | 'rangeCells'>;
type Cell = { row: number; col: number };

export function pasteInput(raw = '', guarded?: string): string {
  if (/^-\d+(\.\d+)?$/.test(raw) && Number.isFinite(Number(raw))) return raw;
  return guarded ?? (/^[=+@\t\r\n-]/.test(raw) ? `'${raw}` : raw);
}

/** A merged cell is selected and copied as its first cell: the step names the whole block, `inputs` only that cell. */
export function pastesMergedCell({ source: { range } }: CopyRange, inputs: string[][]): boolean {
  return inputs.length === 1 && inputs[0].length === 1 && range.kind === 'rowCol' &&
    (range.start.row !== range.end.row || range.start.col !== range.end.col);
}

/** Whether the source of `step` is one merged cell still and it covers only empty cells, there and in its target. */
export function pastesWholeBlock(workbook: PasteWorkbook, sheetIds: readonly string[], { source, target }: CopyRange): boolean {
  const from = source.range, to = target.range;
  if (from.kind !== 'rowCol' || to.kind !== 'rowCol') return false;
  const a1 = (sheet: number, { row, col }: Cell) => workbook.cell(sheet, row, col).a1;
  const coversNothing = (sheet: number, { start, end }: { start: Cell; end: Cell }) =>
    workbook.rangeCells(sheet, `${a1(sheet, start)}:${a1(sheet, end)}`)
      .every((line, r) => line.every(({ input }, c) => r + c === 0 || input === ''));
  try {
    const sheet = sheetIds.indexOf(source.sheetId);
    return workbook.mergedRanges(sheet, a1(sheet, from.start)).some(({ start, end }) =>
      start.row === from.start.row && start.col === from.start.col && end.row === from.end.row && end.col === from.end.col) &&
      coversNothing(sheet, from) && coversNothing(sheetIds.indexOf(target.sheetId), to);
  } catch {
    return false; // a sheet without cells is refused by the step itself
  }
}

/** The steps to try in turn: for a merged cell its block, if that can be pasted whole, then its first cell. */
function pasteAttempts(
  workbook: PasteWorkbook, sheetIds: readonly string[], step: CopyRange, inputs: string[][],
): { step: CopyRange; inputs: string[][] }[] {
  const { source, target } = step;
  const from = source.range, to = target.range;
  if (!pastesMergedCell(step, inputs) || from.kind !== 'rowCol' || to.kind !== 'rowCol') return [{ step, inputs }];
  const single = { inputs, step: { ...step, source: { ...source, range: { ...from, end: from.start } },
    target: { ...target, range: { ...to, end: to.start } } } };
  if (!pastesWholeBlock(workbook, sheetIds, step)) return [single];
  return [{ step, inputs: Array.from({ length: from.end.row - from.start.row + 1 }, (_, r) =>
    Array.from({ length: from.end.col - from.start.col + 1 }, (_, c) => r + c === 0 ? inputs[0][0] : '')) }, single];
}

const lastPaste = new WeakMap<object, { copy: string; version: string }>();

export function prepareRangePaste(
  owner: object, workbook: PasteWorkbook, sheetIds: readonly string[], step: CopyRange, inputs: string[][],
  copiedAt: string, version: string,
) {
  const attempts = pasteAttempts(workbook, sheetIds, step, inputs);
  const { source, target } = attempts[attempts.length - 1].step;
  const from = source.range, to = target.range;
  const copy = JSON.stringify([copiedAt, source]);
  const previous = lastPaste.get(owner);
  const unchanged = copiedAt === version || previous?.version === version && previous.copy === copy;
  const separate = source.sheetId !== target.sheetId || from.kind === 'rowCol' && to.kind === 'rowCol' && (
    from.end.row < to.start.row || to.end.row < from.start.row ||
    from.end.col < to.start.col || to.end.col < from.start.col
  );
  return {
    steps: attempts.map((attempt): CopyRange =>
      unchanged ? attempt.step : { ...attempt.step, expect: { sourceInputs: attempt.inputs } }),
    committed(after: string) {
      if (separate) lastPaste.set(owner, { copy, version: after });
      else lastPaste.delete(owner);
    },
  };
}
