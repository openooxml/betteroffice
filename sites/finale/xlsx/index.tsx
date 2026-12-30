"use client";

import { useEffect, useRef, useState } from "react";
import { Section } from "@/components/Parts";
import { btnGhost, btnPrimary } from "@/lib/buttons";
import { download } from "../docx/download";
import { initialGoal, limit, solve, type Estimate } from "./goal";
import recorded from "./recorded.json";

const [first]: Estimate[] = recorded;
const dollars = new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", maximumFractionDigits: 0 });

async function calculate(goal: number, signal: AbortSignal) {
  const { configureFontCdn } = await import("@betteroffice/fonts");
  configureFontCdn({ baseUrl: false, remote: "off" });
  const [engine, file] = await Promise.all([import("@betteroffice/xlsx"), fetch("/samples/xlsx/hero.xlsx", { signal })]);
  if (!file.ok) throw new Error();
  const [bytes] = await Promise.all([file.arrayBuffer(), engine.initWasm()]);
  signal.throwIfAborted();
  const book = engine.openWorkbook(new Uint8Array(bytes), { recalculate: "stale" });
  try {
    const estimate = await solve(book, goal, signal);
    return { estimate, bytes: estimate.cups === null ? undefined : book.save() };
  } finally {
    book.dispose();
  }
}

export default function Finale() {
  const [input, setInput] = useState(String(first?.goal ?? initialGoal));
  const [live, setLive] = useState<Awaited<ReturnType<typeof calculate>>>();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [sent, setSent] = useState(false);
  const active = useRef<AbortController | null>(null);
  useEffect(() => () => active.current?.abort(), []);
  const estimate = live?.estimate ?? first;
  const result = input && estimate?.goal === Number(input) ? estimate : undefined;

  async function run(goal: number, save = false) {
    if (busy) return;
    const request = new AbortController();
    active.current = request;
    setInput(String(goal));
    setBusy(true);
    setError("");
    setSent(false);
    try {
      const answer = save && live?.estimate.goal === goal ? live : await calculate(goal, request.signal);
      if (request.signal.aborted) return;
      setLive(answer);
      if (save && answer.bytes) {
        download(answer.bytes, "daybreak-coffee.xlsx");
        setSent(true);
      }
    } catch {
      if (!request.signal.aborted) setError("Could not prepare the workbook. Choose a target or press Calculate to try again.");
    } finally {
      if (!request.signal.aborted) setBusy(false);
    }
  }

  return (
    <Section wide id="finale" heading="What would it take?">
      <p className="prose">How many cups a day would Daybreak Coffee need to sell to reach your yearly profit target?</p>
      <form className="mt-item grid grid-cols-1 gap-4" onSubmit={(event) => { event.preventDefault(); void run(Number(input)); }}>
        <label htmlFor="profit-goal" className="text-sm font-medium">Yearly profit in US dollars</label>
        <div className="flex">
          <input type="number" id="profit-goal" required min={0} step={1} inputMode="numeric"
            className="h-11 min-w-0 flex-1 border border-line bg-surface px-3 font-mono text-lg" value={input} disabled={busy}
            onChange={(event) => { setInput(event.target.value); setError(""); setSent(false); }} />
          <button type="submit" className={`${btnPrimary} cursor-pointer motion-reduce:transition-none disabled:cursor-progress`} disabled={busy}>Calculate</button>
        </div>
        <div className="flex flex-wrap gap-2">
          {[50000, initialGoal, 200000].map((goal) => (
            <button type="button" key={goal} disabled={busy} onClick={() => void run(goal)}
              className={`${btnGhost} cursor-pointer px-2 aria-pressed:border-acc aria-pressed:bg-acc-soft motion-reduce:transition-none disabled:cursor-progress`}
              aria-pressed={Number(input) === goal}>{dollars.format(goal)}</button>
          ))}
        </div>
      </form>
      <div role="status" aria-atomic="true" aria-busy={busy} className="my-item border-y border-line py-item">
        {busy ? "Recalculating the café workbook…" : error || (!result ? "Choose a target or press Calculate." : (
          <>
            {result.cups === null ? (
              <p>Even at {limit.toLocaleString("en-US")} cups a day, yearly profit only reaches {dollars.format(result.profit)}.</p>
            ) : (
              <>
                <p className="flex flex-wrap items-baseline gap-x-3 text-lg">
                  <strong className="font-mono text-[clamp(3.5rem,8vw,6rem)] leading-none font-medium tracking-[-0.07em] text-acc">{result.cups}</strong>
                  cups a day
                </p>
                <p className="mt-2">That brings yearly profit to {dollars.format(result.profit)}.</p>
              </>
            )}
            <p className="mt-3 font-mono text-xs leading-relaxed text-ink">
              {live ? "In your browser" : "Recorded"} · {result.count} full workbook calculations in {result.ms} ms.
              {sent && " Download started."}
            </p>
          </>
        ))}
      </div>
      {result && result.cups !== null && !error && (
        <button type="button" className={`${btnPrimary} cursor-pointer motion-reduce:transition-none disabled:cursor-progress`}
          disabled={busy} onClick={() => void run(result.goal, true)}>Download this workbook</button>
      )}
      <p className="mt-item text-sm text-ink">This uses a fresh copy of the workbook. Nothing is uploaded.</p>
    </Section>
  );
}
