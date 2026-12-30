"use client";

import { useState } from "react";
import type { SiteKey } from "@/lib/sites";
import { requestEditor } from "./editors";
import { SNIPPETS, type SnippetId } from "@/snippets";
import recordings from "@/snippets/recorded.json";
import { DocxCard } from "@/pieces/docx/DocxCard";

const recorded: Partial<Record<SnippetId, string>> = recordings;

const text = (value: unknown) => (typeof value === "string" ? value : JSON.stringify(value, null, 2));

export function RunCard({ id, code, title, action = "Run it" }: { id: SnippetId; code: string; title: string; action?: string }) {
  if (id === "docx/agent-proposal" || id === "docx/suggest-change" || id === "docx/add-comment") {
    return <DocxCard id={id} code={code} title={title} action={action} />;
  }
  return <EditorCard id={id} code={code} title={title} action={action} />;
}

function EditorCard({ id, code, title, action }: { id: SnippetId; code: string; title: string; action: string }) {
  const [state, setState] = useState<{ busy: boolean; output?: string; ms?: number; failed?: boolean }>({ busy: false });
  const run = async () => {
    setState((previous) => ({ ...previous, busy: true }));
    try {
      const [{ editor }, snippet] = await Promise.all([requestEditor(id.split("/")[0] as SiteKey), SNIPPETS[id]()]);
      const begin = performance.now();
      const output = await (snippet.default as (editor: unknown) => Promise<unknown>)(editor);
      setState({ busy: false, output: text(output), ms: performance.now() - begin });
    } catch (cause) {
      setState({ busy: false, failed: true, output: cause instanceof Error ? cause.message : String(cause) });
    }
  };
  return (
    <figure data-snippet={id} className="min-w-0 border border-line bg-surface">
      <figcaption className="flex items-center justify-between gap-4 py-3 pr-3 pl-4">
        <span className="text-[1.0625rem] leading-snug font-[560] tracking-[-0.015em]">{title}</span>
        <button
          type="button"
          onClick={() => void run()}
          disabled={state.busy}
          className="h-11 shrink-0 cursor-pointer border border-fg bg-fg px-5 text-sm font-[560] text-bg enabled:hover:bg-transparent enabled:hover:text-fg disabled:cursor-progress"
        >
          {state.busy ? "Running" : action}
        </button>
      </figcaption>
      <div role="status" aria-busy={state.busy} className="border-t border-line-soft px-4 py-3">
        <p className="mb-1 text-xs text-dim">
          {state.busy ? "Running…" : state.failed ? "Run failed" : state.ms !== undefined
            ? `Live · ${state.ms.toFixed(state.ms < 10 ? 1 : 0)} ms in your browser`
            : recorded[id] ? "Recorded" : "Run this example to see the result."}
        </p>
        <pre role="region" aria-label={`Output for “${title}”`} tabIndex={0}
          className="max-h-64 overflow-auto text-sm leading-relaxed whitespace-pre-wrap [overflow-wrap:anywhere]">
          <code data-live-output={state.output === undefined ? undefined : ""}>{state.output ?? recorded[id]}</code>
        </pre>
      </div>
      <details className="border-t border-line-soft">
        <summary className="cursor-pointer px-4 py-3 text-sm text-ink hover:text-fg">View code</summary>
        <pre role="region" aria-label={`Code for “${title}”`} tabIndex={0}
          className="overflow-x-auto px-4 pb-4 text-[0.8125rem] leading-relaxed">
          <code>{code}</code>
        </pre>
      </details>
    </figure>
  );
}
