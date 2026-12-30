"use client";

import { useEffect, useRef, useState } from "react";
import { fileProblem } from "@/lib/file-problem";
import type { Change, Decision } from "@/lib/docx-review";

const SAMPLE = "/samples/docx/tracked-changes.docx";
const KINDS: Record<string, string> = {
  insertion: "added",
  deletion: "deleted",
  rPrChange: "format",
  pPrChange: "format",
  pPrIns: "new paragraph",
  pPrDel: "joined paragraph",
};

interface Loaded {
  name: string;
  bytes?: Uint8Array;
  changes: Change[];
}

const button =
  "h-11 cursor-pointer border px-5 text-sm font-[560] transition-colors disabled:cursor-default disabled:opacity-50";

export function ReviewTool({ sample }: { sample: Change[] }) {
  const [file, setFile] = useState<Loaded>({ name: "tracked-changes.docx", changes: sample });
  const [author, setAuthor] = useState("");
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState("");
  const [result, setResult] = useState<{ blob: Blob; name: string } | null>(null);
  const download = useRef<HTMLAnchorElement>(null);
  const authors = [...new Set(file.changes.map((change) => change.author))];
  const chosen = file.changes.filter((change) => !author || change.author === author).length;

  useEffect(() => {
    if (!result || !download.current) return;
    const url = URL.createObjectURL(result.blob);
    download.current.href = url;
    return () => URL.revokeObjectURL(url);
  }, [result]);

  const work = async (step: () => Promise<void>) => {
    setBusy(true);
    setNote("");
    setResult(null);
    try {
      await step();
    } catch (cause) {
      setNote(fileProblem(cause, "docx"));
    } finally {
      setBusy(false);
    }
  };

  const open = (picked: File) =>
    work(async () => {
      const bytes = new Uint8Array(await picked.arrayBuffer());
      const { listChanges } = await import("@/lib/docx-review");
      const changes = await listChanges(bytes);
      setAuthor("");
      setFile({ name: picked.name, bytes, changes });
      if (!changes.length) setNote("There are no tracked changes in this file.");
    });

  const decide = (decision: Decision) =>
    work(async () => {
      const { settle } = await import("@/lib/docx-review");
      const bytes = file.bytes ?? new Uint8Array(await (await fetch(SAMPLE)).arrayBuffer());
      const start = performance.now();
      const done = await settle(bytes, decision, author || undefined);
      const name = file.name.replace(/\.docx$/i, decision === "accept" ? "-accepted.docx" : "-rejected.docx");
      setNote(`${done.settled} changes ${decision}ed, ${done.left.length} left. Took ${Math.round(performance.now() - start)} ms on your machine.`);
      setResult({ blob: new Blob([done.bytes]), name });
    });

  return (
    <div className="border border-line bg-surface" data-testid="review-tool">
      <div className="flex flex-wrap items-center gap-3 border-b border-line p-4">
        <label className={`${button} inline-flex items-center border-line focus-within:outline-2 focus-within:outline-offset-2 focus-within:outline-acc hover:border-fg`}>
          Open your .docx file
          <input
            type="file"
            accept=".docx"
            className="sr-only"
            disabled={busy}
            onChange={(event) => {
              const picked = event.target.files?.[0];
              event.target.value = "";
              if (picked) void open(picked);
            }}
          />
        </label>
        {authors.length > 1 && (
          <select
            aria-label="Whose changes"
            className={`${button} max-w-full border-line bg-surface`}
            value={author}
            disabled={busy}
            onChange={(event) => {
              setAuthor(event.target.value);
              setResult(null);
              setNote("");
            }}
          >
            <option value="">Changes by everyone</option>
            {authors.map((name) => (
              <option key={name}>{name}</option>
            ))}
          </select>
        )}
        <span className="flex flex-wrap gap-3 sm:ml-auto">
          <button type="button" disabled={busy || !chosen} onClick={() => void decide("reject")} className={`${button} border-line hover:border-fg`}>
            Reject {chosen}
          </button>
          <button type="button" disabled={busy || !chosen} onClick={() => void decide("accept")} className={`${button} border-fg bg-fg text-bg hover:bg-transparent hover:text-fg`}>
            Accept {chosen}
          </button>
        </span>
      </div>
      <div role="status" className="flex flex-wrap items-center gap-x-5 gap-y-2 border-b border-line bg-acc-soft px-4 py-3 text-[0.9375rem] empty:hidden">
        {note}
        {result && (
          <a ref={download} download={result.name} className="textlink font-[560]">
            Download {result.name}
          </a>
        )}
      </div>
      <p className="px-4 pt-4 font-mono text-xs text-dim">
        {file.name}, {file.changes.length} tracked changes
      </p>
      <ul className="max-h-[26rem] list-none overflow-y-auto p-4 pt-2" tabIndex={0} aria-label="Tracked changes in the file">
        {file.changes.map((change) => (
          <li
            key={change.id}
            className={`grid grid-cols-[6.5rem_1fr] gap-x-4 border-t border-line-soft py-2.5 text-[0.9375rem] sm:grid-cols-[7.5rem_1fr_auto] ${author && change.author !== author ? "opacity-40" : ""}`}
          >
            <span className="text-dim">{KINDS[change.kind] ?? change.kind}</span>
            <span className="min-w-0 break-words">
              {change.kind === "deletion" ? <del>{change.text}</del> : change.kind === "insertion" ? <ins className="text-acc no-underline">{change.text}</ins> : change.text}
            </span>
            <span className="col-start-2 text-sm text-dim sm:col-start-auto">{change.author}</span>
          </li>
        ))}
      </ul>
    </div>
  );
}
