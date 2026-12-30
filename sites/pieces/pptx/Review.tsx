"use client";

import { useEffect, useRef, useState, useSyncExternalStore } from "react";
import type { PptxAsyncEditorApi } from "@betteroffice/pptx-react";
import { useEditor } from "@/components/live/editors";

export default function Review() {
  const editor = useEditor("pptx");
  return editor && <Selection editor={editor} />;
}

function Selection({ editor }: { editor: PptxAsyncEditorApi }) {
  const { commands } = editor;
  const id = useSyncExternalStore(
    commands.subscribe,
    () => commands.getState("proposalSelect").value,
    () => null,
  );
  const [message, setMessage] = useState("");

  return id ? (
    <SlideReview key={id} id={id} editor={editor} onDecision={setMessage} />
  ) : (
    <p role="status" className="font-mono text-xs text-ink empty:hidden">{message}</p>
  );
}

function SlideReview({ id, editor, onDecision }: {
  id: string;
  editor: PptxAsyncEditorApi;
  onDecision: (message: string) => void;
}) {
  const original = useRef<HTMLCanvasElement>(null);
  const proposed = useRef<HTMLCanvasElement>(null);
  const [after, setAfter] = useState(true);
  const [painted, setPainted] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");

  useEffect(() => {
    let active = true;
    setPainted(false);
    setError("");
    async function draw() {
      const { paintSlide } = await import("@betteroffice/pptx");
      const deck = await editor.handleAsync();
      const { proposal } = await deck.previewProposal(id);
      const slideId = proposal.changes[0]?.slideId;
      if (!slideId || proposal.staleTargets.length) throw new Error();
      const index = (await deck.snapshot()).slides.findIndex((slide) => slide.id === slideId);
      if (index < 0) throw new Error();
      const frames = [await deck.layoutSlide(index), await deck.layoutProposalSlide(id, index)];
      const canvases = [original.current, proposed.current];
      for (const [i, frame] of frames.entries()) {
        const canvas = canvases[i];
        if (!active || !canvas) return;
        const context = canvas.getContext("2d");
        if (!context) throw new Error();
        canvas.width = frame.width;
        canvas.height = frame.height;
        await paintSlide(context, frame);
      }
      if (active) setPainted(true);
    }
    void draw().catch(() => {
      if (active) setError("Could not preview this change. Reject it and try again.");
    });
    return () => { active = false; };
  }, [editor, id]);

  async function decide(accept: boolean) {
    setBusy(true);
    try {
      const result = await editor.commands.execute(accept ? "proposalAccept" : "proposalReject", { proposalId: id });
      if (!result.ok) setError(result.failure.message);
      else if (result.status === "noop") setError("The proposal is no longer available.");
      else onDecision(accept ? "Star color changed in the open deck." : "Proposal rejected. The star kept its color.");
    } catch {
      setError("Could not finish the review. Check the open deck.");
    } finally {
      setBusy(false);
    }
  }

  const button = "h-10 cursor-pointer border border-line px-3 text-sm enabled:hover:border-fg disabled:cursor-default disabled:border-dashed disabled:bg-surface disabled:text-ink";
  return (
    <div className="border border-line">
      <canvas ref={original} role="img" aria-label="Current star color" hidden={after} className="h-auto w-full" />
      <canvas ref={proposed} role="img" aria-label="Proposed star color" hidden={!after} className="h-auto w-full" />
      <div className="flex flex-wrap gap-2 p-2">
        <button type="button" className={button} disabled={busy || !painted} onClick={() => setAfter(!after)}>
          {after ? "Show before" : "Show after"}
        </button>
        <button type="button" className={`${button} ml-auto`} disabled={busy} onClick={() => void decide(false)}>Reject</button>
        <button type="button" className={`${button} bg-fg text-bg`} disabled={busy || !painted || !!error}
          onClick={() => void decide(true)}>Accept</button>
      </div>
      {error && <p role="alert" className="p-3 text-sm">{error}</p>}
    </div>
  );
}
