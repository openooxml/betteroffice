"use client";

import { useEffect, useState } from "react";
import { agreementSources, useEditor } from "@/components/live/editors";
import { btnGhost, btnPrimary } from "@/lib/buttons";
import { fileProblem } from "@/lib/file-problem";
import type { Proof } from "@/lib/docx-proof";

const sample = "the booking agreement";

function Page({ lines }: { lines: Proof["lines"] }) {
  return (
    <div className="max-h-80 overflow-y-auto border border-line bg-surface py-4 pr-6 pl-3"
      tabIndex={0} role="region" aria-label="Paragraphs in file order. Numbers mark changed paragraphs.">
      {lines.map((line, index) => (
        <span key={index} className="grid h-4 grid-cols-[3ch_1fr] items-center gap-3 font-mono text-xs text-acc">
          <span className="text-right">{line.after !== undefined && index + 1}</span>
          <span className={line.after === undefined ? "h-[3px] bg-dim/30" : "h-[5px] bg-acc"}
            style={{ width: `${Math.max(4, Math.min(100, line.text.length * 1.25))}%` }} />
        </span>
      ))}
    </div>
  );
}

function Change({ text, after }: { text: string; after: string }) {
  let start = 0;
  while (start < Math.min(text.length, after.length) && text[start] === after[start]) start++;
  while (start && /[\d,]/.test(text[start - 1])) start--;
  let end = 0;
  while (end < Math.min(text.length, after.length) - start && text.at(-1 - end) === after.at(-1 - end)) end++;
  while (end && /\d/.test(text[text.length - end])) end--;
  const removed = text.slice(start, text.length - end);
  return (
    <>
      {after.slice(0, start)}
      {removed && <del className="text-dim">{removed}</del>}
      {removed && after.length > start + end && " "}
      <ins className="bg-acc-soft text-acc no-underline">{after.slice(start, after.length - end)}</ins>
      {after.slice(after.length - end)}
    </>
  );
}

export function SaveCheck({ first }: { first: Proof }) {
  const editor = useEditor("docx");
  const [edited, setEdited] = useState(false);
  useEffect(() => {
    setEdited(false);
    return editor?.onDocumentChange(() => setEdited(true));
  }, [editor]);
  const [state, setState] = useState<{ proof: Proof; name: string; ms?: number }>({ proof: first, name: sample });
  const [busy, setBusy] = useState(false);
  const [problem, setProblem] = useState("");
  const { proof, name, ms } = state;
  const hasResult = ms !== undefined || proof.lines[0]?.text === "Booking agreement";
  const changed = proof.lines.flatMap(({ text, after }, i) => after === undefined ? [] : [{ text, after, number: i + 1 }]);

  const check = async (read: () => Promise<ArrayBuffer | Uint8Array>, label: string, own: boolean) => {
    setBusy(true);
    setProblem("");
    try {
      const [{ prove, reviewSample, addOneWord, compare }, buffer] = await Promise.all([import("@/lib/docx-proof"), read()]);
      const begin = performance.now();
      const source = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
      let result: Proof;
      if (!own && edited && editor) {
        const saved = await editor.save();
        if (!saved) throw new Error("Could not save your edits.");
        result = { edit: "Used your edits", ...compare(source, new Uint8Array(saved), true) };
      } else {
        result = await prove(source, own ? addOneWord : reviewSample);
      }
      setState({ proof: result, name: label, ms: performance.now() - begin });
    } catch (cause) {
      setProblem(fileProblem(cause, "docx"));
    } finally {
      setBusy(false);
    }
  };

  return (
    <div className="grid grid-cols-1 items-start gap-x-12 gap-y-head lg:grid-cols-12" data-testid="save-check">
      <div className="lg:col-span-5">
        {hasResult && <Page lines={proof.lines} />}
      </div>
      <div className="min-w-0 [overflow-wrap:anywhere] lg:col-span-7">
        <div role="status" aria-busy={busy}>
          {hasResult ? (
            <>
              <p className="text-[clamp(1.75rem,3.6vw,2.875rem)] leading-[1.02] font-[580] tracking-[-0.045em]">
                <span className="text-acc">{proof.lines.length - changed.length}</span> of {proof.lines.length} paragraphs are the same, byte for byte
              </p>
              <p className="prose mt-item">
                {ms === undefined ? "Recorded check on" : "Checked"} {name}. {proof.edit}, saved a copy and compared the paragraph XML.
                {!!proof.removed && ` Removed ${proof.removed} ${proof.removed === 1 ? "paragraph" : "paragraphs"}.`}
                {" "}{proof.parts.identical} of {proof.parts.total} file parts stayed the same.
                {ms !== undefined && <span className="text-dim"> Took {Math.round(ms)} ms on your machine.</span>}
              </p>
            </>
          ) : <p>Change the fee and the drinks clause in the booking agreement, then compare the saved copy.</p>}
        </div>
        <div className="mt-head flex flex-wrap items-center gap-3" aria-busy={busy}>
          <label className={`${btnGhost} cursor-pointer focus-within:outline-2 focus-within:outline-offset-2 focus-within:outline-acc`}>
            Check your own .docx
            <input
              type="file"
              accept=".docx"
              disabled={busy}
              className="sr-only"
              onChange={(event) => {
                const file = event.target.files?.[0];
                event.target.value = "";
                if (file) void check(() => file.arrayBuffer(), file.name, true);
              }}
            />
          </label>
          <button
            type="button"
            disabled={busy}
            onClick={() => void check(async () => {
              const original = editor && edited && agreementSources.get(editor);
              if (original) return original;
              const response = await fetch("/samples/docx/hero.docx");
              if (!response.ok) throw new Error("Could not load the booking agreement.");
              return response.arrayBuffer();
            }, sample, false)}
            className={`${btnPrimary} order-first cursor-pointer disabled:cursor-progress`}
          >
            {edited && editor ? "Check your own edits" : hasResult ? "Run the sample again" : "Check the booking agreement"}
          </button>
        </div>
        <p className="mt-item max-w-[60ch] text-sm leading-relaxed text-dim">
          The check runs in your browser. Nothing is uploaded. If you choose a file, it adds “Checked.” to the longest paragraph in a copy.
        </p>
        {hasResult && (
          <ul className="mt-part grid gap-3" aria-label="Changed paragraphs">
            {changed.slice(0, 4).map(({ number, text, after }) => (
              <li key={number} className="flex items-baseline gap-3 text-[0.9375rem] leading-relaxed text-ink">
                <span className="font-mono text-sm text-acc"><span className="sr-only">Paragraph </span>{number}</span>
                {text === after ? <span>{text && <q>{text}</q>} The paragraph markup changed.</span>
                  : <q><Change text={text} after={after} /></q>}
              </li>
            ))}
            {changed.length > 4 && <li className="pl-4 text-sm text-dim">and {changed.length - 4} more</li>}
          </ul>
        )}
        <p role="status" className="mt-3 text-sm empty:hidden">{busy ? "Checking…" : problem && `${problem} Try again.`}</p>
      </div>
    </div>
  );
}
