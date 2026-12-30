import type { XlsxAsyncEditorApi } from "@betteroffice/xlsx-react";

export default async function monthlyProfit(editor: XlsxAsyncEditorApi) {
  const catalog = await editor.readCells({ ranges: [] });
  if (!catalog.ok) return catalog.failure.message;
  const year = catalog.sheets.find((entry) => entry.name === "Year");
  if (!year) return "The Year sheet is missing.";
  const read = await editor.readCells({
    ranges: [{ sheetId: year.sheetId, range: { kind: "a1", a1: "A15:B27" } }],
  });
  if (!read.ok) return read.failure.message;
  const { limitedCells, cycleCells, unevaluatedCells } = read.calculation;
  if (limitedCells.length || cycleCells.length || unevaluatedCells?.length) {
    return "Some formulas could not be calculated. Check the workbook.";
  }

  const rows = read.ranges[0].cells.map(([label, profit]) => {
    if (!profit.formula || profit.value.kind !== "number") {
      throw new Error(`Check the profit formula in Year!${profit.a1}.`);
    }
    return { label: label.displayText, profit, amount: profit.value.value };
  });
  const months = rows.slice(0, 12);
  const low = months.reduce((a, b) => a.amount <= b.amount ? a : b);
  return [
    `Lowest monthly profit: ${low.label} · ${low.profit.displayText}`,
    `Year!${low.profit.a1} =${low.profit.formula}`,
    `Full year: ${rows[12].profit.displayText}`,
  ].join("\n");
}
