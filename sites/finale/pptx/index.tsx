"use client";

import { useEffect, useRef, useState } from "react";
import { Section } from "@/components/Parts";
import { btnPrimary } from "@/lib/buttons";
import { download } from "../docx/download";
import recorded from "./recorded.json";

const first: { words?: string; image?: string } = recorded;
type Poster = Awaited<ReturnType<typeof import("./poster").makePoster>>;

export default function Finale() {
  const [input, setInput] = useState(first.words ?? "");
  const [poster, setPoster] = useState<Poster>();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const [sent, setSent] = useState(false);
  const request = useRef<AbortController | null>(null);
  const timer = useRef<number | undefined>(undefined);
  const preview = useRef<HTMLCanvasElement>(null);
  const words = input.trim();

  function cancel() {
    window.clearTimeout(timer.current);
    request.current?.abort();
  }

  useEffect(() => cancel, []);

  async function draw(title: string, save: boolean) {
    cancel();
    const controller = new AbortController();
    request.current = controller;
    setBusy(true);
    setError("");
    try {
      const result = poster?.words === title ? poster : await (await import("./poster")).makePoster(title, controller.signal);
      if (controller.signal.aborted) return;
      const canvas = preview.current;
      const context = canvas?.getContext("2d");
      if (!canvas || !context) throw new Error();
      canvas.width = result.canvas.width;
      canvas.height = result.canvas.height;
      context.drawImage(result.canvas, 0, 0);
      setPoster(result);
      if (save) {
        download(result.bytes, "poster.pptx");
        setSent(true);
      }
    } catch {
      if (!controller.signal.aborted) setError("Could not prepare that slide. Try again or use fewer words.");
    } finally {
      if (!controller.signal.aborted) setBusy(false);
    }
  }

  function change(value: string) {
    cancel();
    setInput(value);
    setError("");
    setSent(false);
    const next = value.trim();
    setBusy(!!next);
    if (!next) setPoster(undefined);
    if (next) timer.current = window.setTimeout(() => void draw(next, false), 280);
  }

  return (
    <Section wide id="finale" heading="The last slide is yours">
      <form className="grid grid-cols-1 items-start gap-item sm:grid-cols-2 sm:items-center"
        onSubmit={(event) => { event.preventDefault(); if (words) void draw(words, true); }}>
        <div className="min-w-0">
          <label htmlFor="poster-words" className="block text-lg font-medium">What should the poster say?</label>
          <input id="poster-words" required maxLength={24} value={input} placeholder="Your words"
            className="mt-3 h-12 w-full min-w-0 border border-line bg-surface px-3 text-lg"
            onFocus={(event) => { if (!poster && input === first.words) event.currentTarget.select(); }}
            onChange={(event) => change(event.target.value)} aria-describedby="poster-limit" />
          <p id="poster-limit" className="mt-2 text-sm text-ink">Up to 24 characters. You get one editable PowerPoint slide.</p>
        </div>
        <div className="relative aspect-square w-full overflow-hidden border border-line bg-[#fff5ef] sm:row-span-2">
          {!poster && (first.image
            ? <img src={first.image} alt={`Bar chart poster reading “${first.words}”`} className="absolute inset-0 w-full" />
            : <p className="absolute inset-0 grid place-items-center p-5 text-center text-[#5a4d46]">Type a title to draw the poster.</p>)}
          <canvas ref={preview} hidden={!poster} className="absolute inset-0 h-full w-full" role="img"
            aria-label={`Bar chart poster reading “${poster?.words}”`} data-title={poster?.words} />
        </div>
        <div className="grid gap-3 self-start">
          <button type="submit" disabled={!words}
            className={`${btnPrimary} cursor-pointer justify-self-start motion-reduce:transition-none disabled:cursor-default`}>Download the slide</button>
          <p role="status" aria-busy={busy} className="text-sm text-ink">
            {error || (busy ? "Fitting your words…" : sent ? "Download started." : poster && words ? "Your slide is ready." : "Your words stay in this browser.")}
          </p>
          {error && <button type="button" className="textlink cursor-pointer justify-self-start" onClick={() => void draw(words, false)}>Try again</button>}
        </div>
      </form>
    </Section>
  );
}
