"use client";

import { useState, type FormEvent } from "react";
import { Download } from "../Download";
import type { changeNumber } from "./formatting";

type Result = Awaited<ReturnType<typeof changeNumber>> & { ms: number };
const sample = "/samples/xlsx/formatting.xlsx";
const button = "inline-flex min-h-11 cursor-pointer items-center justify-center border border-line px-4 text-sm font-medium hover:border-fg";
const input = "mt-1 block h-12 w-full min-w-0 border border-line bg-bg px-3 font-mono text-base text-fg";

function Comparison({ checks }: Pick<Result, "checks">) {
  return (
    <table className="w-full table-fixed border-collapse text-left text-sm tabular-nums sm:text-base">
      <caption className="sr-only">XML records in the original and the saved workbook</caption>
      <thead className="border-b border-line font-mono text-xs text-dim">
        <tr>
          <th className="w-[41%] py-3 pl-3 font-normal" scope="col">In the file</th>
          <th className="w-[18%] py-3 pr-2 text-right font-normal" scope="col">Same</th>
          <th className="py-3 px-3 font-normal" scope="col">Changes</th>
        </tr>
      </thead>
      <tbody>
        {checks.map(({ label, same, total, changed, added, removed, details }) => (
          <tr key={label} className="border-b border-line-soft align-top last:border-b-0">
            <th className="py-3 pl-3 font-medium" scope="row">{label}</th>
            <td className="py-3 pr-2 text-right">{same}</td>
            <td className="px-3 py-3 [overflow-wrap:anywhere]">
              {total === same && !added ? <span className="text-dim">None</span> : (
                <div className="font-medium text-acc">
                  {changed > 0 && <p>{changed} changed</p>}
                  {added > 0 && <p>{added} added</p>}
                  {removed > 0 && <p>{removed} removed</p>}
                </div>
              )}
              {details.length > 0 && (
                <p className="mt-1 font-mono text-xs leading-relaxed text-ink">
                  {label === "Merged ranges" && "Kept "}{details.join(", ")}
                </p>
              )}
            </td>
          </tr>
        ))}
      </tbody>
    </table>
  );
}

export function FormattingTool() {
  const [file, setFile] = useState<File>();
  const [result, setResult] = useState<Result>();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const name = file?.name ?? "formatting.xlsx";

  function clear() {
    setError("");
    setResult(undefined);
  }

  async function submit(event: FormEvent<HTMLFormElement>) {
    event.preventDefault();
    const data = new FormData(event.currentTarget);
    const sheet = file ? String(data.get("sheet")) : "Couriers";
    const cell = file ? String(data.get("cell")).trim().toUpperCase() : "B8";
    const value = Number(data.get("value"));
    clear();
    setBusy(true);
    try {
      const { changeNumber } = await import("./formatting");
      const source = file ?? await fetch(sample);
      if ("ok" in source && !source.ok) throw new Error("Could not load the report. Try again.");
      const bytes = new Uint8Array(await source.arrayBuffer());
      const start = performance.now();
      const saved = await changeNumber(bytes, sheet, cell, value);
      setResult({ ...saved, ms: performance.now() - start });
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "Could not check the workbook. Choose another .xlsx file.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="border border-line bg-surface [overflow-wrap:anywhere]" data-testid="formatting-tool">
      <div className="flex flex-wrap items-center justify-between gap-3 border-b border-line px-4 py-3">
        {file ? (
          <button type="button" className="textlink cursor-pointer text-sm" disabled={busy} onClick={() => {
            clear();
            setFile(undefined);
          }}>Use the monthly report</button>
        ) : <a className="textlink font-mono text-sm" href={sample} download>formatting.xlsx</a>}
        <label className={`${button} focus-within:outline-2 focus-within:outline-offset-2 focus-within:outline-acc`}>
          Check your own .xlsx
          <input type="file" accept=".xlsx" className="sr-only" disabled={busy} onChange={event => {
            const picked = event.target.files?.[0];
            event.target.value = "";
            if (picked) {
              clear();
              setFile(picked);
            }
          }} />
        </label>
      </div>
      <form key={file ? name + file.lastModified : "sample"} onSubmit={submit} onChange={clear}>
        <fieldset disabled={busy} className="grid min-w-0 grid-cols-1 items-end gap-4 p-4 text-sm text-ink sm:grid-cols-2 lg:grid-cols-4">
          {file ? (
            <>
              <p className="sm:col-span-2 lg:col-span-4">In <strong>{name}</strong>, choose a cell with a number you entered. Leave the sheet name empty for the first worksheet.</p>
              <label>Sheet name<input className={input} name="sheet" placeholder="First worksheet" /></label>
              <label>Cell address<input className={input} name="cell" required placeholder="B8" autoComplete="off" /></label>
            </>
          ) : (
            <p className="self-center text-base sm:col-span-2">
              April trips in <span className="font-mono">Couriers!B8</span>
              <strong className="mt-1 block font-mono text-4xl font-medium tracking-tight text-fg">1,425</strong>
            </p>
          )}
          <label>{file ? "New number" : "New trip count"}
            <input name="value" className={input} type="number" step={file ? "any" : 1} min={file ? undefined : 1}
              required defaultValue={file ? "" : 1500} />
          </label>
          <button type="submit" className={`${button} h-12 border-fg bg-fg text-bg disabled:cursor-progress disabled:opacity-60`}>
            {busy ? "Comparing" : "Save and compare"}
          </button>
        </fieldset>
      </form>
      <div role="status" aria-atomic="true" className="border-t border-line bg-acc-soft p-4 empty:hidden">
        {busy ? "Opening the workbook and checking the saved XML." : error || (result && (
          <>
            <div className="flex flex-wrap items-baseline justify-between gap-3">
              <p className="font-medium">
                {result.address} changed from {result.before} to {result.value} in {result.ms.toFixed(1)} ms, including the comparison.
                <span className="sr-only"> The table below lists matching and changed XML records.</span>
              </p>
              <Download name={name.replace(/\.xlsx$/i, "") + "-edited.xlsx"} bytes={result.bytes} />
            </div>
            {result.incomplete && <p>Some formulas could not be calculated. Check the totals before using the copy.</p>}
            {result.warnings.map((message, index) => <p key={index}>The engine reported a save warning. {message}</p>)}
          </>
        ))}
      </div>
      {result && <Comparison checks={result.checks} />}
    </div>
  );
}
