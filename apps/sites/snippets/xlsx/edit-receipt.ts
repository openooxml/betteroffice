import type { XlsxAsyncEditorApi } from "@betteroffice/xlsx-react";

export default async function tryOneMoreCup(editor: XlsxAsyncEditorApi) {
  const catalog = await editor.readCells({ ranges: [] });
  if (!catalog.ok) return catalog.failure.message;
  const year = catalog.sheets.find((entry) => entry.name === "Year");
  if (!year) return "The Year sheet is missing.";
  const target = { sheetId: year.sheetId, range: { kind: "a1", a1: "B2" } } as const;
  const read = await editor.readCells({ ranges: [target] });
  if (!read.ok) return read.failure.message;
  const { value, formula } = read.ranges[0].cells[0][0];
  if (formula || value.kind !== "number") return "Enter cups per day in Year!B2.";

  const write = (cups: number, expectVersion: string) =>
    editor.applyEdits({
      expectVersion,
      history: "none",
      steps: [{ op: "setCellValues", target, values: [[{ kind: "number", value: cups }]] }],
    });

  const trial = await write(value.value + 1, read.version);
  if (!trial.ok) return trial.failure.message;
  if (!trial.applied) return "The cup count stayed the same.";

  const lines = [
    `The agent read ${value.value} cups in Year!B2.`,
    `You changed B2 to ${value.value + 1}.`,
  ];
  const late = await write(value.value, read.version);
  if (late.ok) return [...lines, "The editor accepted the original count."].join("\n");
  if (late.failure.code !== "stale-version") return [...lines, late.failure.message].join("\n");
  lines.push(`Refused: write ${value.value} to B2 with the old version.`);
  if (late.version !== trial.version) return [...lines, "Another edit came in. Retry stopped."].join("\n");

  const reset = await write(value.value, late.version);
  if (!reset.ok) return [...lines, `Retry refused: ${reset.failure.message}`].join("\n");
  const [cell] = reset.receipts[0].changedCells;
  lines.push(cell ? `Retry: restored Year!${cell.a1} to ${value.value} cups.` : "Retry: no change.");
  return lines.join("\n");
}
