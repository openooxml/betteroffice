"use client";

import { Suspense, useCallback, useEffect, useRef, useState } from "react";
import type { PptxAsyncEditorApi, PptxAsyncEditorProps } from "@betteroffice/pptx-react";
import { useWanted } from "@/components/live/editors";
import { useAutoStart } from "@/components/live/useAutoStart";
import Preview from "./Preview";
import { agent, call, note, posterSelection } from "./proposal";
import { useProposal } from "./useProposal";
import styles from "./hero.module.css";

const fonts: PptxAsyncEditorProps["fontSource"] = { bundled: { packs: ["latin", "intl"] } };

async function load(narrow: boolean, signal: AbortSignal, leavePoster: () => void) {
  const { configureFontCdn } = await import("@betteroffice/fonts");
  configureFontCdn({ baseUrl: false, remote: "off" });
  const [editor, response] = await Promise.all([
    import("@betteroffice/pptx-react"),
    fetch(narrow ? "/samples/pptx/hero-narrow.pptx" : "/samples/pptx/hero.pptx", { signal }),
  ]);
  if (!response.ok) throw new Error("Deck unavailable");
  return { editor, ...posterSelection(editor.definePptxPlugin, leavePoster), file: new Uint8Array(await response.arrayBuffer()), narrow };
}

export default function Studio() {
  const [session, setSession] = useState(0);
  return <Slide key={session} replay={session > 0} restart={() => setSession((n) => n + 1)} />;
}

type Model = ReturnType<typeof useProposal>;

function message({ error, review, decision, updates, view, ready, preparing }: Model, started: boolean) {
  if (error) return error;
  if (!ready) return started ? "is opening the deck…" : "wants to make the arrow look alive.";
  if (preparing) return "is preparing the proposal…";
  if (!review) return decision === "Accepted" && updates <= 1
    ? "Your turn: drag the arrow."
    : "Drag a shape or double-click the text.";
  if (view === "deck") return "has a proposal on slide 1.";
  if (view === "building") return "wants to change the arrow.";
  return view === "after" ? "gave the arrow eyes. Keep them?" : "wants to change the arrow. Choose After.";
}

function usePlayback({ ready, view, skip, interrupt }: Model, replay: boolean) {
  const frame = useRef<HTMLDivElement>(null);
  const auto = useAutoStart(frame);
  const wanted = useWanted();
  const [started, setStarted] = useState(replay);
  const playing = view === "waiting" || view === "building";

  useEffect(() => {
    if (wanted || (auto && !matchMedia("(prefers-reduced-motion: reduce)").matches)) setStarted(true);
    if (wanted && !replay) interrupt();
  }, [auto, wanted, replay, interrupt]);

  useEffect(() => {
    if (replay) return;
    try {
      if (sessionStorage.getItem("pptx-poster-seen")) skip();
    } catch {}
  }, [replay, skip]);

  useEffect(() => {
    if (!ready) return;
    try {
      sessionStorage.setItem("pptx-poster-seen", "1");
    } catch {}
  }, [ready]);

  useEffect(() => {
    const slide = frame.current;
    if (!slide || !playing) return;
    const motion = matchMedia("(prefers-reduced-motion: reduce)");
    const check = () => {
      const { bottom, height } = slide.getBoundingClientRect();
      if (document.hidden || motion.matches || bottom <= height / 2) skip();
    };
    check();
    const observer = new IntersectionObserver(check, { threshold: [0, 0.5] });
    observer.observe(slide);
    motion.addEventListener("change", check);
    document.addEventListener("visibilitychange", check);
    window.addEventListener("pagehide", skip);
    return () => {
      observer.disconnect();
      motion.removeEventListener("change", check);
      document.removeEventListener("visibilitychange", check);
      window.removeEventListener("pagehide", skip);
    };
  }, [playing, skip]);

  return { frame, started, playing, start: () => setStarted(true) };
}

function Slide({ replay, restart }: { replay: boolean; restart: () => void }) {
  const [source, setSource] = useState<Awaited<ReturnType<typeof load>>>();
  const model = useProposal();
  const { ready, review, view, interrupt, setError, error, busy, onReady } = model;
  const { frame, started, playing, start } = usePlayback(model, replay);
  const preview = !!review?.frame && (view === "building" || view === "after");
  const connect = useCallback((api: PptxAsyncEditorApi) => {
    if (source) return onReady(api, source.select);
  }, [source, onReady]);

  useEffect(() => {
    if (!started) return;
    const controller = new AbortController();
    void load(matchMedia("(max-width: 47.99rem)").matches, controller.signal, interrupt).then(
      (result) => { if (!controller.signal.aborted) setSource(result); },
      () => { if (!controller.signal.aborted) setError("Could not load the deck."); },
    );
    return () => controller.abort();
  }, [started, setError, interrupt]);

  const retry = !ready && !!error;
  const editing = ready && !model.preparing && !review;

  return (
    <div id="deck" className={styles.studio} data-editing={editing} data-view={view}>
      <div className={styles.desk}>
        <span className={styles.filename}>slide-me.pptx</span>
        {source && model.commands && (
          <div
            className={styles.tools}
            inert={preview || busy}
            onFocusCapture={interrupt}
            onPointerDownCapture={interrupt}
            onKeyDownCapture={interrupt}
          >
            <Tools editor={source.editor} commands={model.commands} />
          </div>
        )}
        {!editing && (
          <div role="group" aria-label="Compare the arrow on slide 1" className={styles.compare}>
            <button type="button" disabled={!review?.frame || busy}
              aria-pressed={view === "before" || view === "waiting"} onClick={() => void model.compare("before")}>
              Before
            </button>
            <button type="button" disabled={!started || busy || (!model.preparing && !review?.frame)}
              aria-pressed={preview && view === "after"} onClick={() => void model.compare("after")}>
              {started && playing ? "Skip build" : "After"}
            </button>
          </div>
        )}
      </div>
      <div
        ref={frame}
        data-testid="live"
        data-ready={ready}
        data-deck={source && (source.narrow ? "square" : "wide")}
        className={`${styles.frame} live-frame`}
      >
        <div className={styles.size} aria-hidden="true" />
        <picture aria-hidden={ready} className={`live-poster absolute inset-0 ${ready ? "opacity-0" : ""}`}>
          <source media="(max-width: 47.99rem)" srcSet="/img/pptx/hero-narrow.webp" />
          <img
            src="/img/pptx/hero-wide.webp" width={1120} height={348}
            className="h-full w-full" fetchPriority="high"
            alt="A four-slide deck. The first slide says “Slide me.” beside an orange arrow."
          />
        </picture>
        {source && (
          <div
            className={`${styles.editor} live-editor ${ready ? "" : "opacity-0"}`}
            inert={!ready || busy || model.failed}
            onFocusCapture={editing ? undefined : interrupt}
            onPointerDownCapture={interrupt}
            onKeyDownCapture={interrupt}
            onBeforeInputCapture={interrupt}
            onCompositionStartCapture={interrupt}
            onPasteCapture={interrupt}
          >
            <Suspense fallback={null}>
              <source.editor.PptxEditor
                file={source.file}
                fileName="slide-me.pptx"
                fontSource={fonts}
                showToolbar={false}
                plugins={source.plugins}
                onReady={connect}
                onDocumentChange={model.onDocumentChange}
                onError={model.onError}
              />
            </Suspense>
          </div>
        )}
        {review?.frame && preview && (
          <div className={styles.preview}>
            <Preview frame={review.frame} build={view === "building"} onPaint={model.onPaint} onError={model.onPaintError} />
          </div>
        )}
      </div>
      <Controls model={model} editing={editing} status={message(model, started)} restart={restart}
        start={start} started={started} retry={retry} />
      <Source edits={model.edits} editing={editing} review={model.review} />
    </div>
  );
}

function Tools({ editor, commands }: { editor: typeof import("@betteroffice/pptx-react"); commands: Model["commands"] }) {
  const { PptxCommandProvider, EditorToolbar, Toolbar, ToolbarCommand, ToolbarSeparator } = editor;
  return (
    <PptxCommandProvider commands={commands}>
      <EditorToolbar mode="commands">
        <Toolbar mode="commands" style={{ margin: 0, borderRadius: 0 }}>
          <ToolbarCommand id="undo" />
          <ToolbarCommand id="redo" />
          <ToolbarSeparator />
          <ToolbarCommand id="tool" />
          <ToolbarCommand id="shapeFill" />
          <ToolbarCommand id="zOrder" />
          <ToolbarSeparator />
          <ToolbarCommand id="bold" />
          <ToolbarCommand id="italic" />
          <ToolbarCommand id="textColor" />
        </Toolbar>
      </EditorToolbar>
    </PptxCommandProvider>
  );
}

function Controls({ model, editing, status, restart, start, started, retry }: {
  model: Model; editing: boolean; status: string; restart: () => void;
  start: () => void; started: boolean; retry: boolean;
}) {
  const { review, updates, busy, decision, failed } = model;
  const speaker = failed ? "Recovery" : editing ? (decision ? `Proposal ${decision.toLowerCase()}.` : "Edit the deck") : "The agent";
  const replay = () => {
    if ((!updates && !failed && decision !== "Accepted") ||
      window.confirm("Start again with the original deck? Your changes will be lost.")) restart();
  };
  return (
    <div className={styles.bar}>
      <p role="status" aria-atomic="true" className={styles.status}>
        <strong>{speaker}</strong>
        <span>{status}</span>
      </p>
      {editing ? (
        <div className={styles.actions}>
          <button type="button" disabled={busy} onClick={replay}>Build it again</button>
          <button type="button" className={styles.primary} disabled={busy} onClick={() => void model.download()}>
            {failed ? "Save recovery copy" : "Download this deck"}
          </button>
        </div>
      ) : (
        <div role="group" aria-label="Review agent proposal" className={`${styles.actions} ${styles.proposal}`}>
          {review ? (
            <>
              <button type="button" disabled={busy} onClick={() => void model.decide(false)}>Reject</button>
              <button type="button" className={styles.primary} disabled={!review.frame || busy}
                onClick={() => void model.decide(true)}>Accept</button>
            </>
          ) : (
            <button type="button" className={styles.primary} data-testid="start-demo"
              onClick={retry ? restart : start} disabled={started && !retry}>
              {retry ? "Try again" : started ? "Preparing…" : "See the proposal"}
            </button>
          )}
        </div>
      )}
    </div>
  );
}

function Source({ edits, review, editing }: { edits: Model["edits"]; review: Model["review"]; editing: boolean }) {
  return (
    <div className={styles.source}>
      <details>
        <summary><code>{call}</code></summary>
        {edits ? (
          <pre tabIndex={0} role="region" aria-label="Proposal edits">
            <code>{`const deck = await api.handleAsync()\nconst edits = ${JSON.stringify(edits, null, 2)}\n${call}`}</code>
          </pre>
        ) : <p>{editing ? "Build it again to see the edits." : "Start the slide to see the edits."}</p>}
      </details>
      <p>
        {review ? `${review.proposal.edits.length} edits proposed in ${review.ms.toFixed(0)} ms by a script; no model runs here.` : "A script makes the call; no model runs here."}
      </p>
    </div>
  );
}
