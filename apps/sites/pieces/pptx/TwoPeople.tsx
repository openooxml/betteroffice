"use client";

import { Suspense, useEffect, useRef, useState } from "react";
import { CollaborationPreview, startStyle } from "@/content/free/CollaborationPreview";

function Slide({ name, left, color }: { name: string; left: string; color: string }) {
  return (
    <div className="relative bg-white">
      <img src="/img/pptx/text-and-shapes.webp" loading="lazy" width={960} height={540} className="block w-full" alt="" />
      <div className="absolute top-[31.33%] h-1/3 w-[19.13%] outline-2" style={{ left, outlineColor: color }}>
        <span className="absolute top-full -left-0.5 px-1.5 text-xs leading-5 text-white" style={{ backgroundColor: color }}>{name}</span>
      </div>
    </div>
  );
}

async function load(signal: AbortSignal) {
  const { configureFontCdn } = await import("@betteroffice/fonts");
  configureFontCdn({ baseUrl: false, remote: "off" });
  const [{ default: Editors }, { initWasm, openPresentation }, response] = await Promise.all([
    import("./TwoEditors"), import("@betteroffice/pptx"), fetch("/samples/pptx/text-and-shapes.pptx", { signal }),
  ]);
  if (!response.ok) throw new Error("Could not load the farm delivery deck.");
  const file = new Uint8Array(await response.arrayBuffer());
  await initWasm();
  signal.throwIfAborted();
  const deck = openPresentation(file, { clientId: 1 });
  try {
    return { Editors, file, seed: deck.encodeStateAsUpdate() };
  } finally {
    deck.dispose();
  }
}

export default function TwoPeople() {
  const [room, setRoom] = useState<Awaited<ReturnType<typeof load>>>();
  const [opening, setOpening] = useState(false);
  const [error, setError] = useState("");
  const request = useRef<AbortController | null>(null);
  useEffect(() => () => request.current?.abort(), []);

  async function start() {
    setOpening(true);
    setError("");
    const controller = new AbortController();
    request.current = controller;
    try {
      const result = await load(controller.signal);
      if (!controller.signal.aborted) setRoom(result);
    } catch (cause) {
      if (!controller.signal.aborted) setError(cause instanceof Error ? cause.message : "Could not load the deck.");
    } finally {
      if (!controller.signal.aborted) setOpening(false);
    }
  }

  return (
    <div className="min-w-0">
      {room ? (
        <Suspense fallback={<p role="status">Opening the deck…</p>}>
          <room.Editors file={room.file} seed={room.seed} onError={setError} />
        </Suspense>
      ) : (
        <CollaborationPreview
          action={<button type="button" data-testid="two-people" data-ready="false" disabled={opening}
            onClick={() => void start()} className={startStyle}>
            {opening ? "Opening…" : "Open the deck twice"}
          </button>}
          hint="Highlight Deliver in Ida’s copy and watch the same box change in Sol’s."
        >
          <Slide name="Ida" left="6%" color="#1f45d6" />
          <Slide name="Sol" left="74.85%" color="#b8470b" />
        </CollaborationPreview>
      )}
      {error && (
        <p role="alert" className="mt-3 text-sm">
          {error}{" "}
          {room && <button type="button" className="textlink cursor-pointer" onClick={() => {
            setRoom(undefined);
            setError("");
          }}>Close both copies</button>}
        </p>
      )}
    </div>
  );
}
