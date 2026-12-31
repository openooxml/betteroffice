"use client";

import { useEffect, useRef, useState, type CSSProperties, type ReactNode } from "react";
import type { DocxEditorRef } from "@betteroffice/docx-react";
import { requestEditor, useEditor } from "@/components/live/editors";
import { btnGhost, btnPrimary } from "@/lib/buttons";
import { SNIPPETS, type SnippetId } from "@/snippets";

type Id = Extract<SnippetId, `docx/${string}`>;
type Note = { author: string; text: string; date?: string };
type Result = { notes: Note[]; decide: (accept: boolean) => Promise<string | void>; editor?: DocxEditorRef };
type Decided = { accept: boolean; text?: string };

/** The result stands on paper, white in the dark too. */
const PAPER = { "--bo-fg": "#14171c", "--bo-bg": "#ffffff", "--bo-line": "rgb(0 0 0 / 0.16)" } as CSSProperties;

const CLAUSE = "The first set starts at 20:30.";
const MEAL = "The Club gives each musician one warm meal and free drinks.";
const SENTENCE = { max: 78, text: "The doors open at 19:30." };
const COMMENT = { max: 120, text: "Two of us are vegetarian." };

async function run(id: Id, text: string, name: string): Promise<Result> {
  if (id === "docx/agent-proposal") {
    const [{ editor }, snippet] = await Promise.all([requestEditor("docx"), SNIPPETS[id]()]);
    return { ...await snippet.default(editor), editor };
  }
  const [{ withDocument }, response] = await Promise.all([import("@/lib/docx-review"), fetch("/samples/docx/hero.docx")]);
  if (!response.ok) throw new Error("Could not load the agreement.");
  const bytes = new Uint8Array(await response.arrayBuffer());
  if (id === "docx/suggest-change") {
    const snippet = await SNIPPETS[id]();
    return withDocument(bytes, session => snippet.default(session, text, name));
  }
  const snippet = await SNIPPETS[id]();
  return withDocument(bytes, session => snippet.default(session, text));
}

const time = (date?: string) =>
  date && new Date(date).toLocaleString("en-GB", { day: "numeric", month: "long", hour: "2-digit", minute: "2-digit" });

function Paper({ id, result, decided }: { id: Id; result?: Result; decided?: Decided }) {
  const open = result && !decided;
  const [first] = result?.notes ?? [];
  const added = <ins className="text-[#1f45d6] decoration-1 underline-offset-4">{first?.text}</ins>;
  let page: ReactNode;
  if (id === "docx/agent-proposal") {
    page = (
      <p className="font-serif text-2xl leading-snug text-[#2f5d62]">
        {open ? <><del className="text-[#5b6673]">Booking agreement</del> {added}</> : decided?.text ?? "Booking agreement"}
      </p>
    );
  } else if (id === "docx/suggest-change") {
    page = <p>{decided?.text ?? CLAUSE} {open && added}</p>;
  } else {
    page = <p><mark className={`text-inherit ${open ? "bg-[#1f45d6]/12" : "bg-transparent"}`}>{MEAL}</mark></p>;
  }
  return <div className="text-[1.0625rem] leading-relaxed">{page}</div>;
}

function Notes({ id, result, decided }: { id: Id; result: Result; decided?: Decided }) {
  const comment = id === "docx/add-comment";
  if (decided) return <p className="font-[560]">{comment ? "Resolved." : decided.accept ? "Accepted." : "Rejected."}</p>;
  return (
    <ul className="grid gap-2">
      {result.notes.map(({ author, text, date }) => (
        <li key={author + text}>
          <strong className="font-[620]">{author}</strong>{" "}
          {comment ? text : <span className="text-[#5b6673]">{date ? `suggests this, ${time(date)}` : "proposes a new title"}<span className="sr-only">: {text}</span></span>}
        </li>
      ))}
    </ul>
  );
}

export function DocxCard({ id, code, title, action }: { id: Id; code: string; title: string; action: string }) {
  const agent = id === "docx/agent-proposal";
  const comment = id === "docx/add-comment";
  const editor = useEditor("docx");
  const [name, setName] = useState("Kim");
  const [text, setText] = useState((comment ? COMMENT : SENTENCE).text);
  const [result, setResult] = useState<Result>();
  const [decided, setDecided] = useState<Decided>();
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState("");
  const open = !!result && !decided;
  const latest = useRef<Result>(undefined);
  latest.current = result;
  const submit = useRef<HTMLButtonElement>(null);
  const answer = useRef<HTMLButtonElement>(null);
  const moveFocus = useRef(false);
  useEffect(() => {
    if (busy || !moveFocus.current) return;
    moveFocus.current = false;
    (open ? answer : submit).current?.focus({ preventScroll: true });
  }, [busy, open]);
  useEffect(() => {
    if (result?.editor && result.editor !== editor) {
      setResult(undefined);
      setDecided(undefined);
      setError("");
    }
  }, [editor, result]);

  async function act(work: () => Promise<void>) {
    moveFocus.current = true;
    setBusy(true);
    setError("");
    try {
      await work();
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : "Could not run the example.");
    } finally {
      setBusy(false);
    }
  }
  const start = () => act(async () => {
    const next = await run(id, text.trim(), name.trim());
    setDecided(undefined);
    setResult(next);
  });
  const decide = (accept: boolean) => act(async () => {
    if (!result) return;
    try {
      const text = await result.decide(accept);
      if (latest.current === result) setDecided({ accept, text: text ?? undefined });
    } catch (cause) {
      if (latest.current !== result) return;
      setResult(undefined);
      throw cause;
    }
  });

  const field = "mt-1.5 block h-11 w-full min-w-0 border border-line bg-bg px-3 text-base text-fg disabled:opacity-60";
  return (
    <figure data-snippet={id} className="min-w-0 border border-line bg-surface">
      <div className="grid grid-cols-1 lg:grid-cols-2">
        <form className="flex min-w-0 flex-col items-start gap-4 p-item" onSubmit={event => { event.preventDefault(); if (!busy && !open) void start(); }}>
          <h4 className="text-[1.0625rem] leading-snug font-[560] tracking-[-0.015em]">{title}</h4>
          {!agent && (
            <label className="w-full text-sm text-ink">
              {comment ? "Your comment" : "Sentence"}
              <input required maxLength={(comment ? COMMENT : SENTENCE).max} className={field} value={text}
                disabled={busy || open} onChange={event => setText(event.target.value)} />
            </label>
          )}
          {!agent && !comment && (
            <label className="w-full text-sm text-ink">
              Name
              <input required maxLength={32} className={field} value={name}
                disabled={busy || open} onChange={event => setName(event.target.value)} />
            </label>
          )}
          <button ref={submit} type="submit" className={`${btnPrimary} disabled:opacity-40`} disabled={busy || open || !text.trim() || !name.trim()}>
            {busy && !open ? "One moment…" : error ? "Try again" : action}
          </button>
          {agent && <a className="textlink text-sm" href="#agreement">See it in the agreement at the top</a>}
        </form>
        <div style={PAPER} className="flex min-w-0 flex-col justify-between gap-item border-t border-line bg-white p-item text-[#1f2a37] [overflow-wrap:anywhere] lg:min-h-64 lg:border-t-0 lg:border-l">
          <Paper id={id} result={result} decided={decided} />
          <div className="grid content-end gap-3 text-sm empty:hidden lg:min-h-28">
            <div role="status" aria-atomic="true" data-live-output={result && !error ? "" : undefined}>
              {error || (result && <Notes id={id} result={result} decided={decided} />)}
            </div>
            {open && (
              <div className="flex gap-2">
                <button ref={answer} type="button" className={btnPrimary} disabled={busy} onClick={() => void decide(true)}>{comment ? "Resolve" : "Accept"}</button>
                {!comment && <button type="button" className={btnGhost} disabled={busy} onClick={() => void decide(false)}>Reject</button>}
              </div>
            )}
          </div>
        </div>
      </div>
      <details className="border-t border-line-soft">
        <summary className="cursor-pointer px-item py-3 text-sm text-ink hover:text-fg">View code</summary>
        <pre role="region" aria-label={`Code for “${title}”`} tabIndex={0} className="overflow-x-auto px-item pb-item text-[0.8125rem] leading-relaxed">
          <code>{code}</code>
        </pre>
      </details>
    </figure>
  );
}
