import { initWasm, openWorkbook } from "@betteroffice/xlsx";

export async function reviseBudget(file: Uint8Array) {
  await initWasm();
  const book = openWorkbook(file);
  try {
    const catalog = book.readCells({ ranges: [] });
    if (!catalog.ok) throw new Error(catalog.failure.message);
    const sheet = catalog.sheets.find(s => s.name === "Budget");
    if (!sheet) throw new Error("Missing Budget sheet.");

    const target = (a1: string) =>
      ({ sheetId: sheet.sheetId, range: { kind: "a1", a1 } } as const);
    const totals = () => {
      const read = book.readCells({ ranges: ["D9", "D18", "D21"].map(target) });
      if (!read.ok) throw new Error(read.failure.message);
      return read.ranges.map(range => {
        const cell = range.cells[0][0];
        if (cell.value.kind !== "number") throw new Error(cell.a1 + " needs a number.");
        return { text: cell.displayText, number: cell.value.value };
      });
    };

    const before = totals();
    const edit = book.applyEdits({
      expectVersion: catalog.version,
      steps: [{ op: "setCellInputs", target: target("D9"), inputs: [["45800"]] }],
    });
    if (!edit.ok) throw new Error(edit.failure.message);
    if (!edit.applied || !edit.receipts[0]?.changed) throw new Error("D9 did not change.");
    book.recalculate();
    const after = totals();
    return {
      before: before.map(cell => cell.text),
      after: after.map(cell => cell.text),
      extra: after[2].number - before[2].number,
      bytes: book.save(),
    };
  } finally {
    book.dispose();
  }
}
