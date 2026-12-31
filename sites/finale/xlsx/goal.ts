import type { WorkbookHandle } from "@betteroffice/xlsx";

export const initialGoal = 100000;
export const limit = 1000;

export type Estimate = { goal: number; cups: number | null; profit: number; count: number; ms: number };

export async function solve(book: WorkbookHandle, goal: number, signal?: AbortSignal): Promise<Estimate> {
  const catalog = book.readCells({ ranges: [] });
  if (!catalog.ok) throw new Error(catalog.failure.message);
  const year = catalog.sheets.find((sheet) => sheet.name === "Year");
  if (!year) throw new Error("Missing Year sheet.");
  const cell = (a1: string) => ({ sheetId: year.sheetId, range: { kind: "a1", a1 } } as const);
  let version = catalog.version;
  let count = 0;
  let ms = 0;
  let profit = 0;
  let current = -1;

  async function tryCups(cups: number) {
    if (signal) {
      await new Promise<void>((resolve) => setTimeout(resolve, 0));
      signal.throwIfAborted();
    }
    const start = performance.now();
    const edit = book.applyEdits({
      expectVersion: version,
      history: "none",
      steps: [{ op: "setCellValues", target: cell("B2"), values: [[{ kind: "number", value: cups }]] }],
    });
    if (!edit.ok) throw new Error(edit.failure.message);
    const status = book.recalculate();
    count++;
    const read = book.readCells({ ranges: [cell("B5")] });
    ms += performance.now() - start;
    if (!read.ok) throw new Error(read.failure.message);
    const { formula, value } = read.ranges[0].cells[0][0];
    if (!formula || value.kind !== "number" || !Number.isFinite(value.value) || status.budgetExhausted ||
      status.limitedCells.length || status.unevaluatedCells?.length || read.calculation.cycleCells.length) {
      throw new Error("Incomplete calculation.");
    }
    version = read.version;
    current = cups;
    profit = value.value;
  }

  let low = 0;
  let high = limit;
  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    await tryCups(mid);
    if (profit >= goal) high = mid;
    else low = mid + 1;
  }
  if (current !== low) await tryCups(low);
  return { goal, cups: profit >= goal ? low : null, profit, count, ms: Math.round(ms * 10) / 10 };
}
