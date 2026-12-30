import { initWasm, openWorkbook } from "@betteroffice/xlsx";
import { compare } from "./compare";

export async function changeNumber(file: Uint8Array, sheetName: string, a1: string, value: number) {
  if (!Number.isFinite(value) || !/^[A-Z]{1,3}[1-9]\d{0,6}$/.test(a1)) {
    throw new Error("Enter one cell address and a number.");
  }
  await initWasm();
  const book = openWorkbook(file);
  try {
    const catalog = book.readCells({ ranges: [] });
    if (!catalog.ok) throw new Error(catalog.failure.message);
    const sheet = catalog.sheets.find(s => sheetName ? s.name === sheetName : !s.kind || s.kind === "worksheet");
    if (!sheet) throw new Error("Sheet not found. Check the name on the tab.");
    const target = { sheetId: sheet.sheetId, range: { kind: "a1", a1 } } as const;

    const read = book.readCells({ ranges: [target] });
    if (!read.ok) throw new Error(read.failure.message);
    const cell = read.ranges[0].cells[0][0];
    if (cell.formula !== null || cell.value.kind !== "number") {
      throw new Error("Choose a cell with a number you typed in. Formulas stay in place.");
    }
    const edit = book.applyEdits({
      expectVersion: read.version,
      steps: [{ op: "setCellValues", target, values: [[{ kind: "number", value }]] }],
    });
    if (!edit.ok) throw new Error(edit.failure.message);
    if (!edit.applied || !edit.receipts[0]?.changed) throw new Error("Choose a different number.");

    const calculation = book.recalculate();
    const { bytes, warnings } = book.saveWithWarnings();
    const incomplete = calculation.budgetExhausted || calculation.limitedCells.length ||
      calculation.unevaluatedCells?.length;
    return {
      address: sheet.name + "!" + a1,
      before: cell.value.value,
      value,
      bytes,
      warnings: warnings.map(warning => warning.message),
      incomplete: Boolean(incomplete),
      checks: compare(file, bytes),
    };
  } finally {
    book.dispose();
  }
}
