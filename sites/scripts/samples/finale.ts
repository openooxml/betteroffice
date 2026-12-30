import { readFileSync, writeFileSync } from "node:fs";
import { sign } from "../../finale/docx/sign.ts";
import { initialGoal, solve } from "../../finale/xlsx/goal.ts";
import { openXlsx, readCell } from "./check-xlsx.ts";

const root = new URL("../../", import.meta.url);
const sample = (format: string) => new Uint8Array(readFileSync(new URL(`public/samples/${format}/hero.${format}`, root)));

await sign(sample("docx"), "Nora");
console.log("Verified the band’s signature in the saved agreement.");

const times: number[] = [];
for (let run = 0; run < 5; run++) {
  const copy = await openXlsx(sample("xlsx"), { recalculate: "stale" });
  try {
    times.push((await solve(copy, initialGoal)).ms);
  } finally {
    copy.dispose();
  }
}
const middle = times.sort((a, b) => a - b)[2];

const book = await openXlsx(sample("xlsx"), { recalculate: "stale" });
try {
  const result = { ...(await solve(book, initialGoal)), ms: middle };
  if (result.cups === null) throw new Error("The sample target is unreachable.");
  const saved = await openXlsx(book.save(), { recalculate: "stale" });
  try {
    const cups = readCell(saved, 0, "B2").value;
    const profit = readCell(saved, 0, "B5").value;
    if (cups.kind !== "number" || cups.value !== result.cups ||
        profit.kind !== "number" || Math.abs(profit.value - result.profit) > 0.001) {
      throw new Error("The saved café workbook differs from the calculation.");
    }
  } finally {
    saved.dispose();
  }
  writeFileSync(new URL("finale/xlsx/recorded.json", root), `${JSON.stringify([result], null, 2)}\n`);
  console.log(result);
} finally {
  book.dispose();
}
