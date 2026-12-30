"use client";

import { useState } from "react";

export function CopyButton({ text, label }: { text: string; label: string }) {
  const [state, setState] = useState("Copy");
  return (
    <button
      type="button"
      aria-label={`${state}: ${label}`}
      className="-my-1 cursor-pointer px-2 py-1 text-ink hover:text-fg"
      onClick={() =>
        void navigator.clipboard.writeText(text).then(
          () => setState("Copied"),
          () => setState("Not copied"),
        )
      }
      onBlur={() => setState("Copy")}
    >
      <span aria-live="polite">{state}</span>
    </button>
  );
}
