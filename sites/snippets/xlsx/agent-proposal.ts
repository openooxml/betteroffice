import type { XlsxAsyncEditorApi } from "@betteroffice/xlsx-react";

export default async function proposeRaise(editor: XlsxAsyncEditorApi) {
  const agentId = "Payroll agent";
  const catalog = await editor.readCells({ ranges: [] });
  if (!catalog.ok) return catalog.failure.message;
  const sheet = catalog.sheets.findIndex((entry) => entry.name === "Year");
  if (sheet < 0) return "The Year sheet is missing.";
  const live = catalog.sheets[sheet].sheetId;
  const target = (sheetId: string, a1: string) => ({ sheetId, range: { kind: "a1", a1 } } as const);
  const read = await editor.readCells({ ranges: [target(live, "D4"), target(live, "B5")] });
  if (!read.ok) return read.failure.message;
  const [pay, before] = read.ranges.map(({ cells }) => cells[0][0]);
  if (pay.formula || pay.value.kind !== "number") return "Enter hourly pay in Year!D4.";
  const status = read.calculation;
  if (!before.formula || before.value.kind !== "number" || status.limitedCells.length ||
    status.cycleCells.length || status.unevaluatedCells?.length) return "Check yearly profit in Year!B5.";

  const rate = pay.value.value + 1;
  const { openWorkbookSession } = await import("@betteroffice/xlsx");
  const copy = await openWorkbookSession(await editor.save(), { png: false });
  try {
    const saved = await copy.call.readCells({ ranges: [] });
    if (!saved.ok) return saved.failure.message;
    const id = saved.sheets.find((entry) => entry.name === "Year")?.sheetId;
    if (!id) return "The saved copy has no Year sheet.";
    const trial = await copy.call.applyEdits({
      expectVersion: saved.version,
      steps: [{ op: "setCellValues", target: target(id, "D4"), values: [[{ kind: "number", value: rate }]] }],
    });
    if (!trial.ok) return trial.failure.message;
    const profit = await copy.call.readCells({ ranges: [target(id, "B5"), target(id, "D4")] });
    if (!profit.ok) return profit.failure.message;
    const [after, raised] = profit.ranges.map(({ cells }) => cells[0][0]);
    const { limitedCells, cycleCells, unevaluatedCells } = profit.calculation;
    if (after.value.kind !== "number" || limitedCells.length || cycleCells.length || unevaluatedCells?.length) {
      return "Could not calculate the new profit. Check the workbook.";
    }

    const { proposals, version } = await editor.readProposals();
    if (version !== read.version) return "The sheet changed. Run again for the new figures.";
    let proposal = proposals.find((p) => p.agentId === agentId);
    if (!proposal) {
      if (!editor.proposeChanges) return "Proposals are unavailable.";
      const result = await editor.proposeChanges({
        agentId,
        note: "Give each barista a $1 hourly raise.",
        edits: [{ sheet, row: 3, col: 3, input: String(rate) }],
      });
      if (!result.ok) return `Refused: ${result.failure.message}`;
      proposal = { ...result.proposal, stale: false };
    }
    const panel = await editor.commands.execute("proposalsPanel", { open: true });
    if (!panel.ok) return panel.failure.message;
    const cell = proposal.cells[0];
    if (proposal.stale || cell?.newText !== raised.displayText || await editor.version() !== read.version) {
      return "The sheet changed. Review the pending raise in the workbook.";
    }
    const change = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", signDisplay: "exceptZero" });
    return [
      `Hourly pay     ${cell.oldText} → ${cell.newText}`,
      `Yearly profit  ${before.displayText} → ${after.displayText}`,
      `Change         ${change.format(after.value.value - before.value.value)}`,
    ].join("\n");
  } finally {
    await copy.dispose();
  }
}
