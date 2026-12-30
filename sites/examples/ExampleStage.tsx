"use client";

import { useCallback, useEffect, useState, type ReactNode } from "react";

export interface Saved {
  name: string;
  bytes: Uint8Array<ArrayBuffer>;
}

interface Picture {
  src: string;
  width: number;
  height: number;
}

interface Props {
  poster: { wide: Picture; narrow: Picture; alt: string };
  weight: string;
  /** What to do once it runs. */
  hint: string;
  /** Loads the example's own files and returns it, ready to render. */
  load: () => Promise<(receive: (file: Saved) => void) => ReactNode>;
}

export function ExampleStage({ poster, weight, hint, load }: Props) {
  const [example, setExample] = useState<{ render: (receive: (file: Saved) => void) => ReactNode }>();
  const [state, setState] = useState<"idle" | "loading" | "failed">("idle");
  const [saved, setSaved] = useState<{ name: string; size: number; url: string }>();

  useEffect(() => () => void (saved && URL.revokeObjectURL(saved.url)), [saved]);

  const run = async () => {
    setState("loading");
    try {
      const [render, { configureFontCdn }] = await Promise.all([load(), import("@betteroffice/fonts")]);
      configureFontCdn({ baseUrl: false, remote: "off" });
      setExample({ render });
    } catch {
      setState("failed");
    }
  };

  const receive = useCallback(({ name, bytes }: Saved) => {
    setSaved({ name, size: bytes.byteLength, url: URL.createObjectURL(new Blob([bytes])) });
  }, []);

  return (
    <div className="border border-line bg-surface" data-testid="example" data-ready={!!example}>
      {example ? (
        <div className="example-body grid grid-cols-1 gap-3 p-3 text-sm">{example.render(receive)}</div>
      ) : (
        <div>
          <picture>
            <source media="(max-width: 40rem)" srcSet={poster.narrow.src} width={poster.narrow.width} height={poster.narrow.height} />
            <img {...poster.wide} alt={poster.alt} className="block h-auto w-full" />
          </picture>
          <div className="flex flex-wrap items-center gap-x-5 gap-y-3 border-t border-line p-4">
            <button
              type="button"
              onClick={() => void run()}
              disabled={state === "loading"}
              className="h-12 cursor-pointer bg-fg px-6 text-sm font-[560] text-bg disabled:cursor-progress disabled:opacity-60"
            >
              {state === "loading" ? "Starting" : "Run this example"}
            </button>
            <p className="font-mono text-xs text-dim" role="status">
              {state === "failed" ? "The editor did not load. Try again." : `The real editor, ${weight}, from this site.`}
            </p>
          </div>
        </div>
      )}
      <p className="border-t border-line-soft px-4 py-3 font-mono text-xs text-dim empty:hidden" aria-live="polite">
        {saved && (
          <>
            onSave received {saved.size.toLocaleString("en-US")} bytes.{" "}
            <a href={saved.url} download={saved.name} className="textlink">
              Download what your server would get
            </a>
          </>
        )}
        {example && !saved && hint}
      </p>
    </div>
  );
}
