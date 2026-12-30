"use client";

import { useState } from "react";
import type { SaveTest, Way } from "@/lib/docx-save-tests";
import { fileProblem } from "@/lib/file-problem";

export interface TestRow {
  file: string;
  title: string;
  local?: boolean;
  result?: SaveTest;
}

function Result({ way }: { way: Way }) {
  return (
    <>
      <span className={way.missing.length ? "font-[560]" : "font-[560] text-acc"}>
        {way.missing.length ? `${way.missing.reduce((sum, [, before, after]) => sum + before - after, 0)} XML elements fewer` : "0 XML elements fewer"}
      </span>
      <span className="block text-sm text-dim">
        {way.parts.identical} of {way.parts.total} parts identical
      </span>
      {way.missing.length > 0 && (
        <span className="mt-1 block font-mono text-xs leading-5 break-words text-ink">
          {way.missing.slice(0, 8).map(([name, before, after]) => `${name} ${before} → ${after}`).join(", ")}
          {way.missing.length > 8 && ` and ${way.missing.length - 8} more kinds`}
        </span>
      )}
    </>
  );
}

const button = "h-11 cursor-pointer border px-5 text-sm font-[560] transition-colors disabled:cursor-progress disabled:opacity-60";

export function SaveTests({ rows }: { rows: TestRow[] }) {
  const [tests, setTests] = useState(rows);
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState("");

  const work = async (step: () => Promise<string>) => {
    setBusy(true);
    setNote("");
    try {
      setNote(await step());
    } catch (cause) {
      setNote(fileProblem(cause, "docx"));
    } finally {
      setBusy(false);
    }
  };

  const again = () =>
    work(async () => {
      const { testSaving } = await import("@/lib/docx-save-tests");
      const start = performance.now();
      for (const { file } of rows) {
        const result = await testSaving(new Uint8Array(await (await fetch(`/samples/docx/${file}`)).arrayBuffer()));
        setTests((now) => now.map((row) => (!row.local && row.file === file ? { ...row, result } : row)));
      }
      return `Five documents, ten saves, ${Math.round(performance.now() - start)} ms on your machine.`;
    });

  const own = (file: File) =>
    work(async () => {
      const { testSaving } = await import("@/lib/docx-save-tests");
      const result = await testSaving(new Uint8Array(await file.arrayBuffer()));
      const upload = { file: file.name, title: file.name, result, local: true };
      setTests((now) => [upload, ...now.filter((row) => !row.local || row.file !== file.name)]);
      return `${file.name} is in the first row.`;
    });

  return (
    <div data-testid="save-tests">
      <div className="flex flex-wrap items-center gap-3">
        <label className={`${button} inline-flex items-center border-fg bg-fg text-bg focus-within:outline-2 focus-within:outline-offset-2 focus-within:outline-acc`}>
          Test your own .docx
          <input
            type="file"
            accept=".docx"
            className="sr-only"
            disabled={busy}
            onChange={(event) => {
              const file = event.target.files?.[0];
              event.target.value = "";
              if (file) void own(file);
            }}
          />
        </label>
        <button type="button" disabled={busy} onClick={() => void again()} className={`${button} border-line hover:border-fg`}>
          {busy ? "Testing" : "Repeat all five"}
        </button>
        <span role="status" className="text-sm text-ink">{note}</span>
      </div>
      <p className="mt-3 text-sm text-dim">The tests run in your browser. No file is uploaded.</p>
      <table className="datatable versus mt-part table-fixed">
        <caption className="sr-only">What each way of saving changed in each document</caption>
        <thead>
          <tr>
            <th scope="col" className="w-[30%]">
              <span className="sr-only">Document</span>
            </th>
            <th scope="col">
              <span className="name">Editor save</span>
              <span className="terms">saveYrsDocx, the way File &gt; Save works</span>
            </th>
            <th scope="col">
              <span className="name">Rebuilt from the model</span>
              <span className="terms">repackDocx, for programs that build documents</span>
            </th>
          </tr>
        </thead>
        <tbody>
          {tests.map(({ file, title, result, local }) => (
            <tr key={local ? `upload/${file}` : file}>
              <th scope="row" className="break-words">
                {local ? title : (
                  <a href={`/samples/docx/${file}`} download className="textlink">
                    {title}
                  </a>
                )}
                {result && <span className="block text-sm font-normal text-dim">{result.elements.toLocaleString("en-US")} elements</span>}
              </th>
              <td>{result && <Result way={result.editor} />}</td>
              <td>{result && <Result way={result.model} />}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
