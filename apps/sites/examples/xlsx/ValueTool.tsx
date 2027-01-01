"use client";

import { useEffect, useRef, useState } from "react";
import { fileProblem } from "@/lib/file-problem";
import type { Formula } from "@/lib/xlsx-values";

const SAMPLE = "/samples/xlsx/order.xlsx";
const SHOWN = 200;
const button =
  "h-11 cursor-pointer border px-5 text-sm font-[560] transition-colors disabled:cursor-default disabled:opacity-50";

export function ValueTool({ sample }: { sample: Formula[] }) {
  const [file, setFile] = useState<{ name: string; bytes?: Uint8Array; formulas: Formula[] }>({ name: "order.xlsx", formulas: sample });
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState("");
  const [result, setResult] = useState<{ blob: Blob; name: string } | null>(null);
  const download = useRef<HTMLAnchorElement>(null);
  const missing = file.formulas.filter((item) => item.before === undefined).length;

  useEffect(() => {
    if (!result || !download.current) return;
    const url = URL.createObjectURL(result.blob);
    download.current.href = url;
    return () => URL.revokeObjectURL(url);
  }, [result]);

  const work = async (step: () => Promise<void>) => {
    setBusy(true);
    setNote("");
    setResult(null);
    try {
      await step();
    } catch (cause) {
      setNote(fileProblem(cause, "xlsx"));
    } finally {
      setBusy(false);
    }
  };

  const open = (picked: File) =>
    work(async () => {
      const bytes = new Uint8Array(await picked.arrayBuffer());
      const { storedValues } = await import("@/lib/xlsx-values");
      const formulas = storedValues(bytes);
      setFile({ name: picked.name, bytes, formulas });
      if (!formulas.length) setNote("There are no formulas in this file.");
    });

  const run = () =>
    work(async () => {
      const { calculate } = await import("@/lib/xlsx-values");
      const bytes = file.bytes ?? new Uint8Array(await (await fetch(SAMPLE)).arrayBuffer());
      const start = performance.now();
      const done = await calculate(bytes);
      setFile({ ...file, bytes, formulas: done.formulas });
      const calculated = done.formulas.filter((item) => item.after !== undefined).length;
      const summary = done.reportFull
        ? "At least 10,000 formulas were not calculated."
        : `${calculated} of ${done.formulas.length} formulas calculated and stored in ${Math.round(performance.now() - start)} ms.`;
      setNote(summary + (done.budgetExhausted ? " The calculation reached its limit." : ""));
      setResult({ blob: new Blob([done.bytes as BlobPart]), name: file.name.replace(/\.xlsx$/i, "-calculated.xlsx") });
    });

  return (
    <div className="border border-line bg-surface" data-testid="value-tool">
      <div className="flex flex-wrap items-center gap-3 border-b border-line p-4">
        <label className={`${button} inline-flex items-center border-line focus-within:outline-2 focus-within:outline-offset-2 focus-within:outline-acc hover:border-fg`}>
          Open your .xlsx file
          <input
            type="file"
            accept=".xlsx"
            className="sr-only"
            disabled={busy}
            onChange={(event) => {
              const picked = event.target.files?.[0];
              event.target.value = "";
              if (picked) void open(picked);
            }}
          />
        </label>
        <button
          type="button"
          disabled={busy || !file.formulas.length}
          onClick={() => void run()}
          className={`${button} border-fg bg-fg text-bg hover:bg-transparent hover:text-fg sm:ml-auto`}
        >
          {busy ? "Calculating" : "Calculate and store"}
        </button>
      </div>
      <div role="status" className="flex flex-wrap items-center gap-x-5 gap-y-2 border-b border-line bg-acc-soft px-4 py-3 text-[0.9375rem] empty:hidden">
        {note}
        {result && (
          <a ref={download} download={result.name} className="textlink font-[560]">
            Download {result.name}
          </a>
        )}
      </div>
      <p className="px-4 pt-4 font-mono text-xs text-dim">
        {file.name}, {file.formulas.length} formulas, {missing} without a stored value
      </p>
      <div className="max-h-[26rem] overflow-auto p-4 pt-2" tabIndex={0} role="region" aria-label="Formulas in the file">
        <table className="w-full min-w-[30rem] border-collapse text-left text-[0.9375rem]">
          <thead className="font-mono text-xs text-dim">
            <tr>
              <th scope="col" className="py-2 pr-4 font-normal">Cell</th>
              <th scope="col" className="py-2 pr-4 font-normal">Formula</th>
              <th scope="col" className="py-2 pr-4 text-right font-normal">Stored now</th>
              <th scope="col" className="py-2 text-right font-normal">Result</th>
            </tr>
          </thead>
          <tbody>
            {file.formulas.slice(0, SHOWN).map((item) => (
              <tr key={`${item.sheet}!${item.cell}`} className="border-t border-line-soft">
                <th scope="row" className="py-2.5 pr-4 font-normal text-dim">{item.cell}</th>
                <td className="py-2.5 pr-4 font-mono text-[0.8125rem] break-all">{item.formula}</td>
                <td className="py-2.5 pr-4 text-right tabular-nums">{item.before ?? <span className="text-dim">nothing</span>}</td>
                <td className="py-2.5 text-right font-[560] text-acc tabular-nums">
                  {item.skipped
                    ? item.before === undefined ? "Not calculated" : "Not calculated, old value kept"
                    : item.unknown ? "Unknown" : item.after ?? ""}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {file.formulas.length > SHOWN && <p className="pt-3 text-sm text-dim">and {file.formulas.length - SHOWN} more</p>}
      </div>
    </div>
  );
}
