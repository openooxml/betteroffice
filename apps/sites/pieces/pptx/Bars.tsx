"use client";

import { useRef, useState } from "react";
import type { ShapeReceipt } from "@betteroffice/pptx";
import type { PptxAsyncEditorApi } from "@betteroffice/pptx-react";
import { requestEditor, useEditor } from "@/components/live/editors";
import plotNextBar from "@/snippets/pptx/plot-data";
import recordings from "@/snippets/recorded.json";

const recorded: Record<string, string> = recordings;
const id = "pptx/plot-data";

type Result = { editor: PptxAsyncEditorApi; receipt: ShapeReceipt; ms: number; name?: string };

async function paint(canvas: HTMLCanvasElement, { editor, receipt }: Result) {
  const { paintSlide } = await import("@betteroffice/pptx");
  const deck = await editor.handleAsync();
  const { slides } = await deck.snapshot();
  const index = slides.findIndex((slide) => slide.id === receipt.slideId);
  const added = slides[index]?.shapes.find((shape) => shape.id === receipt.shapeId);
  if (!added) throw new Error("The new rectangle is no longer on the slide.");
  const frame = await deck.layoutSlide(index);
  const context = canvas.getContext("2d");
  if (!context) throw new Error("Could not draw the slide.");
  canvas.width = frame.width;
  canvas.height = frame.height;
  await paintSlide(context, frame);
  return `${added.name} · ${added.height / 914400} inches high`;
}

export default function Bars({ code }: { code: string }) {
  const live = useEditor("pptx");
  const [result, setResult] = useState<Result>();
  const [message, setMessage] = useState("");
  const [busy, setBusy] = useState(false);
  const canvas = useRef<HTMLCanvasElement>(null);
  const current = result?.editor === live ? result : undefined;

  async function run() {
    setBusy(true);
    setMessage("");
    try {
      const { editor } = await requestEditor("pptx");
      if (!canvas.current) return;
      const start = performance.now();
      const receipt = await plotNextBar(editor);
      const ms = performance.now() - start;
      if (typeof receipt === "string") return setMessage(receipt);
      if (!canvas.current) return;
      const added = { editor, receipt, ms };
      try {
        const name = await paint(canvas.current, added);
        setResult({ ...added, name });
      } catch {
        setResult(added);
        setMessage("Could not preview the edited slide.");
      }
    } catch (cause) {
      setMessage(cause instanceof Error ? cause.message : "Could not add the rectangle.");
    } finally {
      setBusy(false);
    }
  }

  return (
    <figure data-snippet={id} className="min-w-0 border border-line bg-surface">
      <figcaption className="flex items-center justify-between gap-4 py-3 pr-3 pl-4">
        <span className="text-[1.0625rem] font-[560]">Draw the next rectangle</span>
        <button type="button" disabled={busy} onClick={() => void run()}
          className="h-11 shrink-0 cursor-pointer border border-fg bg-fg px-5 text-sm font-[560] text-bg enabled:hover:bg-transparent enabled:hover:text-fg disabled:cursor-progress">
          {busy ? "Running" : "Run it"}
        </button>
      </figcaption>
      <div className={`grid grid-cols-1 items-center gap-4 border-t border-line-soft px-4 py-3 ${current?.name ? "sm:grid-cols-[minmax(0,1fr)_minmax(0,2fr)]" : ""}`}>
        <div role="status" aria-busy={busy} className="min-w-0 text-sm [overflow-wrap:anywhere]">
          {!result && !message && recorded[id] && (
            <>
              <p className="mb-1 text-xs text-dim">Recorded</p>
              <code>{recorded[id]}</code>
            </>
          )}
          {current && (
            <>
              <p className="mb-1 text-xs text-dim">Live · {current.ms.toFixed(1)} ms in your browser</p>
              <code data-live-output>{current.name ?? "Rectangle added"}</code>
              <dl className="my-2 grid grid-cols-[auto_1fr] gap-x-3 font-mono text-xs leading-5">
                <dt>Slide ID</dt><dd>{current.receipt.slideId}</dd>
                <dt>Shape ID</dt><dd>{current.receipt.shapeId}</dd>
                <dt>Index</dt><dd>{current.receipt.index}</dd>
              </dl>
            </>
          )}
          {message || (result && !current ? "The deck closed." : "")}
        </div>
        <canvas ref={canvas} hidden={!current?.name} role="img" aria-label={`Slide after adding ${current?.name}`}
          className="h-auto w-full border border-line" />
      </div>
      {(current || message) && <a className="textlink inline-block px-4 py-3 text-sm" href="#deck">See the slide in the editor</a>}
      <details className="border-t border-line-soft">
        <summary className="cursor-pointer px-4 py-3 text-sm">View code</summary>
        <pre role="region" aria-label="Code for drawing the next rectangle" tabIndex={0}
          className="overflow-x-auto px-4 pb-4 text-[0.8125rem] leading-relaxed"><code>{code}</code></pre>
      </details>
    </figure>
  );
}
