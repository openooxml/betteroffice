"use client";

import { useState } from "react";
import { Download } from "./Download";

interface Output {
  before: (string | undefined)[];
  after: (string | undefined)[];
  bytes: Uint8Array;
  extra?: number;
  ms: number;
}

const examples = {
  xlsx: {
    file: "budget.xlsx",
    action: "Pay €45,800 and recalculate",
    before: ["47,900", "16,130", "4,033"],
    rows: ["D9 · Teachers", "D18 · Result", "D21 · Reserve"],
    run: async (bytes: Uint8Array) => (await import("./xlsx/headless")).reviseBudget(bytes),
  },
  pptx: {
    file: "layouts-and-theme.pptx",
    action: "Rename slide 2",
    before: ["Welcome to the workshop", "Your first week", "Good to know"],
    rows: ["Slide 1", "Slide 2", "Slide 3"],
    run: async (bytes: Uint8Array) => (await import("./pptx/headless")).retitle(bytes),
  },
};

export function Headless({ format }: { format: keyof typeof examples }) {
  const { file, action, rows, run, before } = examples[format];
  const [busy, setBusy] = useState(false);
  const [output, setOutput] = useState<Output>();
  const [error, setError] = useState("");
  const path = `/samples/${format}/${file}`;

  async function execute() {
    setBusy(true);
    setOutput(undefined);
    setError("");
    try {
      const response = await fetch(path);
      if (!response.ok) throw new Error("Could not load the sample. Try again.");
      const bytes = new Uint8Array(await response.arrayBuffer());
      const start = performance.now();
      const result = await run(bytes);
      setOutput({ ...result, ms: performance.now() - start });
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "The file could not be saved.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <div className="border border-line bg-surface" data-testid="headless">
      <div className="flex flex-wrap items-center justify-between gap-4 p-4">
        <a href={path} download className="textlink font-mono text-sm">{file}</a>
        <button type="button" disabled={busy} onClick={execute}
          className="min-h-12 cursor-pointer bg-fg px-5 text-sm font-[560] text-bg disabled:cursor-progress disabled:opacity-60">
          {busy ? "Running" : action}
        </button>
      </div>
      <table className="w-full table-fixed border-collapse text-left text-sm sm:text-base">
          {output && <caption className="border-t border-line px-4 py-5 text-left">
            <span className="block font-mono text-xs text-dim">
              {output.extra === undefined ? "New title on slide 2" : "Extra money for the reserve"}
            </span>
            <strong className="mt-1 block text-[clamp(1.75rem,4vw,3rem)] leading-tight font-[560] tracking-[-0.04em] text-acc">
              {output.extra === undefined ? output.after[1] : `€${output.extra.toLocaleString("en-US")}`}
            </strong>
          </caption>}
          <thead className="border-y border-line font-mono text-xs text-dim">
            <tr>{[format === "xlsx" ? "Cell (EUR)" : "Slide", "Before", "After"].map(label =>
              <th className="px-2 py-2 font-normal sm:px-4" scope="col" key={label}>{label}</th>
            )}</tr>
          </thead>
          <tbody>
            {(output?.before ?? before).map((value, i) => (
              <tr key={i} className="border-b border-line-soft align-top tabular-nums [overflow-wrap:anywhere]">
                <th scope="row" className="px-2 py-3 font-normal text-ink sm:px-4">{rows[i]}</th>
                <td className="px-2 py-3 sm:px-4">{value ?? "No title"}</td>
                <td className={`px-2 py-3 sm:px-4 ${output && value !== output.after[i] ? "bg-acc-soft font-semibold text-acc" : ""}`}>
                  {output && (output.after[i] ?? "No title")}
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      <div role="status" className="flex flex-wrap items-center justify-between gap-2 px-4 pb-4 text-sm text-ink">
        {busy ? "Loading the engine and editing a copy." : error || (output ? (
          <>
            <span className="pt-4 font-mono text-xs">
              <span className="sr-only">{output.extra === undefined ? `Slide 2 now reads ${output.after[1]}. ` : `The reserve grew by ${output.extra} euros. `}</span>
              {output.bytes.byteLength.toLocaleString("en-US")} bytes saved in {output.ms.toFixed(1)} ms including engine load
            </span>
            <span className="pt-4"><Download name={`revised-${file}`} bytes={output.bytes} /></span>
          </>
        ) : <a className="textlink" href="#mount">{format === "xlsx" ? "Try the grid instead" : "Open the slide viewer"}</a>)}
      </div>
    </div>
  );
}
