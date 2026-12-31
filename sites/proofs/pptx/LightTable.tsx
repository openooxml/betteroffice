"use client";

import { fileProblem } from "@/lib/file-problem";
import { useEffect, useRef, useState } from "react";
import type { Check, Parts, Edit } from "./check";

export interface Sample extends Parts {
  slug: string;
  title: string;
  cover: string;
  file: string;
  edit: Edit;
}

function Differences({ result }: { result: Parts }) {
  const groups = [
    { label: "Changed", paths: result.partsChanged },
    { label: "Added", paths: result.partsAdded },
    { label: "Removed", paths: result.partsRemoved },
  ];
  return (
    <dl className="mt-3 text-sm [overflow-wrap:anywhere]">
      {groups.filter(({ paths }) => paths.length).map(({ label, paths }) => (
        <div key={label} className="grid grid-cols-[5rem_1fr]">
          <dt className="text-dim">{label}</dt>
          <dd className="min-w-0 font-mono text-xs leading-6">{paths.length <= 3 ? paths.join(", ") : (
            <details>
              <summary className="cursor-pointer">{paths.length} parts</summary>
              <div role="region" aria-label={`${label} file paths`} tabIndex={0} className="max-h-40 overflow-auto">
                <ul>{paths.map((path) => <li key={path}>{path}</li>)}</ul>
              </div>
            </details>
          )}</dd>
        </div>
      ))}
    </dl>
  );
}

function Result({ sample, check }: { sample?: Sample; check?: Check }) {
  const result = check ?? sample;
  if (!result) return null;
  return (
    <>
      <p className="text-[clamp(1.625rem,3vw,2.5rem)] leading-[1.05] font-[570] tracking-[-0.04em]">
        <span className="text-acc">{result.partsIdentical} of {result.partsTotal}</span> parts are the same, byte for byte
      </p>
      <p id="deck-edit" className="mt-4 leading-snug text-ink">
        {check ? <>{check.edit}<br />Verified after reopening in your browser ({check.ms.toFixed(1)} ms).</>
          : <><a href={`/compatibility#${sample?.slug}`} className="textlink">Recorded check</a> · {sample?.edit.label}.</>}
      </p>
      <Differences result={result} />
    </>
  );
}

function Slide({ sample, small = false }: { sample: Sample; small?: boolean }) {
  return (
    <img src={`/img/pptx/${sample.slug}.webp`} width={960} height={540}
      alt={small ? "" : `Original first slide. ${sample.cover}`}
      loading="lazy" className="block aspect-video w-full border border-line bg-white object-contain" />
  );
}

function ContactSheet({ samples, selected, select, upload, busy }: {
  samples: Sample[];
  selected?: Sample;
  select: (sample: Sample) => void;
  upload: (file: File) => void;
  busy: boolean;
}) {
  return (
    <div id="sample-decks" className="mt-part grid grid-cols-2 gap-x-3 gap-y-5 border-y border-line bg-surface p-3 sm:gap-5 sm:p-5 lg:grid-cols-4" role="group" aria-label="Choose a deck">
      {samples.map((sample, index) => (
        <button key={sample.slug} type="button" onClick={() => select(sample)} aria-pressed={sample.slug === selected?.slug}
          aria-controls="deck-check" className="group flex cursor-pointer flex-col gap-2 text-left text-sm leading-tight">
          <span className="block w-full group-hover:outline group-hover:outline-fg group-aria-pressed:outline-2 group-aria-pressed:outline-acc">
            <Slide sample={sample} small />
          </span>
          <span className="flex items-baseline gap-2 group-aria-pressed:font-semibold">
            <span className="font-mono text-xs text-dim group-aria-pressed:text-acc" aria-hidden="true">0{index + 1}</span>
            {sample.title}
          </span>
        </button>
      ))}
      <label className="flex cursor-pointer flex-col gap-2 text-sm leading-tight focus-within:outline-2 focus-within:outline-offset-4 focus-within:outline-fg">
        <span className="grid aspect-video place-items-center border border-dashed border-acc bg-acc-soft text-4xl font-light text-acc hover:bg-bg" aria-hidden="true">+</span>
        <span className="font-semibold">Check your own .pptx</span>
        <input type="file" accept=".pptx" disabled={busy} className="sr-only" aria-describedby="own-check" onChange={(event) => {
          const file = event.target.files?.[0];
          event.target.value = "";
          if (file) upload(file);
        }} />
      </label>
    </div>
  );
}

export default function LightTable({ samples }: { samples: Sample[] }) {
  const [sample, setSample] = useState<Sample | undefined>(samples[0]);
  const [own, setOwn] = useState("");
  const [result, setResult] = useState<Check>();
  const [error, setError] = useState("");
  const [busy, setBusy] = useState(false);
  const request = useRef<AbortController | null>(null);
  const detail = useRef<HTMLDivElement>(null);
  useEffect(() => () => request.current?.abort(), []);

  function select(next?: Sample, name = "") {
    request.current?.abort();
    setSample(next);
    setOwn(name);
    setBusy(false);
    setResult(undefined);
    setError("");
    detail.current?.focus({ preventScroll: true });
    detail.current?.scrollIntoView({ block: "nearest" });
  }

  async function run(file?: File) {
    if (busy || (!file && !sample)) return;
    if (file) select(undefined, file.name);
    const controller = new AbortController();
    request.current = controller;
    const { signal } = controller;
    setError("");
    setBusy(true);
    try {
      const read = async () => {
        if (file) return file.arrayBuffer();
        const response = await fetch(sample!.file, { signal });
        if (!response.ok) throw new Error("Could not load this deck.");
        return response.arrayBuffer();
      };
      const { configureFontCdn } = await import("@betteroffice/fonts");
      configureFontCdn({ baseUrl: false, remote: "off" });
      const [{ check }, bytes] = await Promise.all([import("./check"), read()]);
      if (signal.aborted) return;
      const answer = await check(new Uint8Array(bytes), signal, file ? undefined : sample?.edit);
      if (!signal.aborted) setResult(answer);
    } catch (cause) {
      if (!signal.aborted) setError(fileProblem(cause, "pptx"));
    } finally {
      if (!signal.aborted) setBusy(false);
    }
  }

  return (
    <div data-testid="save-check">
      <div id="deck-check" ref={detail} tabIndex={-1} role="group" aria-label={sample?.title ?? own}
        className="grid grid-cols-1 items-center gap-5 lg:grid-cols-[1.4fr_1fr] lg:gap-12">
        {sample ? (
          <figure>
            <Slide sample={sample} />
            <figcaption className="mt-2 flex flex-wrap items-baseline justify-between gap-2 text-sm">
              <strong>{sample.title} · Original</strong>
              <a className="textlink" href={`/editor?file=${sample.slug}`}>Open in the editor</a>
            </figcaption>
          </figure>
        ) : (
          <div className="min-w-0 border border-line bg-surface p-5 [overflow-wrap:anywhere]">
            <strong>{own}</strong>
            {result && <Identical paths={result.identical} />}
          </div>
        )}
        <div className="min-w-0">
          <div role="status" aria-atomic="true" aria-busy={busy}>
            {busy && !sample ? "Changing one word, saving and comparing the parts…"
              : error ? <p className="[overflow-wrap:anywhere]">Check failed. {error}</p>
              : <Result sample={sample} check={result} />}
          </div>
          {sample && (
            <button type="button" aria-disabled={busy} aria-describedby={error ? undefined : "deck-edit"} onClick={() => void run()}
              className="mt-5 min-h-11 cursor-pointer bg-[var(--site-stage)] px-4 py-2 text-sm font-semibold text-black hover:bg-fg hover:text-bg aria-disabled:cursor-progress">
              {busy ? "Checking…" : error ? "Try again" : "Repeat this edit and check"}
            </button>
          )}
          {result && sample && !error && <Identical paths={result.identical} />}
        </div>
      </div>
      <ContactSheet samples={samples} selected={sample} select={select} upload={(file) => void run(file)} busy={busy} />
      <p className="mt-3 text-sm text-dim" id="own-check">
        Your file stays in this browser. The check replaces one word in a copy and leaves the original alone.
      </p>
    </div>
  );
}

function Identical({ paths }: { paths: string[] }) {
  return (
    <details className="mt-3 text-sm">
      <summary className="textlink cursor-pointer">See unchanged parts ({paths.length})</summary>
      <div role="region" aria-label="Unchanged file paths" tabIndex={0}
        className="mt-2 max-h-44 overflow-auto font-mono text-xs leading-5 [overflow-wrap:anywhere]">
        <ul>{paths.map((path) => <li key={path}>{path}</li>)}</ul>
      </div>
    </details>
  );
}
