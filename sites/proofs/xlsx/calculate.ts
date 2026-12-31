import type { WorkbookSession } from "@betteroffice/xlsx";

const target = { sheetId: "sheet:0", range: { kind: "a1", a1: "L10" } } as const;

async function evaluate({ call }: WorkbookSession, formula: string) {
  const expectVersion = await call.version();
  const now = new Date();
  const nowSerial = (now.getTime() - now.getTimezoneOffset() * 60000) / 86400000 + 25569;
  const start = performance.now();
  const result = await call.applyEdits({
    expectVersion,
    history: "none",
    calculation: { nowSerial },
    steps: [{ op: "setCellInputs", target, inputs: [[formula]] }],
  });
  const ms = performance.now() - start;
  if (!result.ok) throw new Error(result.failure.message);
  const read = await call.readCells({ ranges: [target] });
  if (!read.ok) throw new Error(read.failure.message);
  const cell = read.ranges[0].cells[0][0];
  if (!cell.formula) throw new Error("The engine read this as text. Check the formula.");
  const { limitedCells, cycleCells, unevaluatedCells } = read.calculation;
  const issue = cycleCells.length ? "This formula refers back to itself."
    : limitedCells.length ? "The calculation reached an engine limit."
    : unevaluatedCells?.length ? "The engine could not calculate this formula."
    : cell.value.kind === "error" ? "The formula returned an error." : "";
  return { value: cell.displayText || "Empty cell", ms, issue };
}

export async function calculate(formula: string, signal: AbortSignal) {
  const { configureFontCdn } = await import("@betteroffice/fonts");
  configureFontCdn({ baseUrl: false, remote: "off" });
  const [{ openWorkbookSession }, file] = await Promise.all([
    import("@betteroffice/xlsx"),
    fetch("/samples/xlsx/hero.xlsx", { signal }),
  ]);
  if (!file.ok) throw new Error("Could not load the café workbook.");
  const session = await openWorkbookSession(await file.arrayBuffer(), { signal, png: false, recalculate: "stale" });
  let closed = false;
  const close = () => {
    if (!closed) void session.dispose().catch(() => {});
    closed = true;
  };
  signal.addEventListener("abort", close, { once: true });
  try {
    signal.throwIfAborted();
    return await evaluate(session, formula);
  } finally {
    signal.removeEventListener("abort", close);
    close();
  }
}
