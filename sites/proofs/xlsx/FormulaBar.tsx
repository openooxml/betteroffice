"use client";

import { useEffect, useRef, useState } from "react";
import { calculate } from "./calculate";

type Example = { name: string; input: string };
type Result = { value: string; ms?: number; issue: string; expected?: string };

const examples: Example[] = [
  { name: "Peak month", input: "=XLOOKUP(MAX(B15:B26),B15:B26,A15:A26)" },
  { name: "Monthly average", input: "=ROUND(AVERAGE(B15:B26),2)" },
  { name: "Months over $4,000", input: '=COUNTIF(B15:B26,">4000")' },
];

const faults = [
  { name: "MMULT", input: "=ROUND(MMULT({1,2;3,4},{1;1}),0)", expected: "3" },
  { name: "SERIESSUM", input: "=ROUND(SERIESSUM(0.5,0,2,{1,1,1}),2)", expected: "1.31" },
];

function normalize(input: string) {
  const clean = input.trim();
  return clean.startsWith("=") ? clean : `=${clean}`;
}

function displayResult(value: string) {
  if (!/^[+-]?\d+(\.\d+)?$/.test(value)) return value;
  const [whole, fraction] = value.split(".");
  const grouped = whole.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  return fraction === undefined ? grouped : `${grouped}.${fraction}`;
}

export default function FormulaBar({ formula, saved }: { formula: string; saved: string }) {
  const choices: Example[] = [{ name: "Full year", input: formula }, ...examples];
  const [input, setInput] = useState(formula);
  const [result, setResult] = useState<Result>({ value: saved, issue: "" });
  const [busy, setBusy] = useState(false);
  const pending = useRef<AbortController | null>(null);
  const timer = useRef<number | undefined>(undefined);

  function cancel() {
    window.clearTimeout(timer.current);
    pending.current?.abort();
  }
  useEffect(() => cancel, []);

  function run(raw: string, delay = 0) {
    cancel();
    setInput(raw);
    const expression = normalize(raw);
    if (expression === "=") {
      setBusy(false);
      setResult({ value: "", issue: "Enter a formula to see the result." });
      return;
    }
    const request = new AbortController();
    pending.current = request;
    setBusy(true);
    timer.current = window.setTimeout(async () => {
      try {
        const answer = await calculate(expression, request.signal);
        const compact = expression.replace(/\s/g, "").toUpperCase();
        const fault = faults.find(({ input }) => input === compact);
        if (!request.signal.aborted) setResult({ ...answer, expected: fault?.expected });
      } catch (cause) {
        if (!request.signal.aborted) {
          setResult({ value: "", issue: cause instanceof Error ? cause.message : "Could not calculate this formula." });
        }
      } finally {
        if (!request.signal.aborted) setBusy(false);
      }
    }, delay);
  }

  function button({ name, input: value }: Example) {
    return (
      <button key={name} type="button" aria-pressed={normalize(input) === value} onClick={() => run(value)}
        className="min-h-10 cursor-pointer border border-line px-3 text-sm hover:border-acc aria-pressed:border-acc aria-pressed:bg-acc-soft aria-pressed:text-fg">
        {name}
      </button>
    );
  }

  const location = result.ms === undefined ? "Yearly profit, from Year!B27" : "Result in Year!L10";
  const figure = "font-mono text-[clamp(2rem,4vw,3.75rem)] leading-none font-medium tracking-[-0.06em]";
  return (
    <div className="min-w-0" data-testid="formula-check">
      <form onSubmit={(event) => { event.preventDefault(); run(input); }}>
        <label htmlFor="cafe-formula" className="mb-2 block text-sm font-medium">Try a formula in Year!L10</label>
        <div className="grid grid-cols-[auto_minmax(0,1fr)] border-2 border-acc bg-surface focus-within:outline-2 focus-within:outline-offset-3 focus-within:outline-fg sm:grid-cols-[auto_minmax(0,1fr)_auto]">
          <span aria-hidden="true" className="grid place-items-center border-r border-line px-3 font-mono text-lg text-acc italic">fx</span>
          <textarea
            id="cafe-formula"
            rows={2}
            value={input}
            onChange={(event) => run(event.target.value, 500)}
            onKeyDown={(event) => {
              if (event.key !== "Enter" || event.shiftKey || event.nativeEvent.isComposing) return;
              event.preventDefault();
              run(input);
            }}
            className="min-w-0 resize-y px-2 py-3 font-mono text-base leading-tight tracking-tight break-all outline-none sm:px-4 sm:text-lg"
            autoComplete="off" autoCapitalize="off" autoCorrect="off" spellCheck={false}
          />
          <button type="submit" className="col-span-2 min-h-11 cursor-pointer bg-acc px-3 text-sm font-semibold text-bg hover:bg-fg focus-visible:outline-offset-[-5px] focus-visible:outline-bg sm:col-span-1">
            Calculate
          </button>
        </div>
      </form>
      <div role="status" aria-atomic="true" aria-busy={busy} className="min-h-32 py-5 [overflow-wrap:anywhere]">
        {busy ? <p className="text-sm text-dim">Calculating…</p> : (
          <>
            {result.value && (
              <dl className="flex flex-wrap items-baseline gap-x-5 gap-y-3 text-sm text-ink">
                {result.expected && (
                  <div>
                    <dt className="mb-2">Expected in Year!L10</dt>
                    <dd className={figure}>{result.expected}</dd>
                  </div>
                )}
                <div className="min-w-0">
                  <dt className="mb-2">{result.expected ? "Actual in Year!L10" : location}</dt>
                  <dd className={`${figure} text-acc`}>{displayResult(result.value)}</dd>
                </div>
              </dl>
            )}
            {result.ms !== undefined && <p className="mt-2 font-mono text-xs text-dim">{result.ms.toFixed(1)} ms in your browser</p>}
            {result.issue && <p className="mt-2 text-sm text-ink">{result.issue}</p>}
          </>
        )}
      </div>
      <div role="group" aria-label="Try a formula" className="flex flex-wrap gap-2">
        {choices.map(button)}
      </div>
      <div role="group" aria-labelledby="formula-faults" className="mt-6 border-t border-line pt-4">
        <h3 id="formula-faults" className="font-semibold">Where it goes wrong today</h3>
        <p className="mt-1 mb-3 text-sm text-ink">Inside ROUND, both examples give a wrong number. Alone in the cell, both are right.</p>
        <div className="flex flex-wrap gap-2">{faults.map(button)}</div>
      </div>
    </div>
  );
}
