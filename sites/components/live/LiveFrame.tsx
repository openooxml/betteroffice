"use client";

import { Suspense, useRef, type ReactNode } from "react";
import type { SiteKey } from "@/lib/sites";
import { requestEditor } from "./editors";
import { useAutoStart } from "./useAutoStart";

/**
 * A box of fixed size: a sharp picture of the editor first, then the editor itself fades in over it.
 * `ready` says that the editor shows the same content as the picture.
 */
export function LiveFrame({
  format,
  poster,
  posterClass = "h-full w-full object-cover object-left-top",
  alt,
  weight,
  ready,
  failed = false,
  className,
  children,
}: {
  format: SiteKey;
  poster: { wide: string; narrow: string; dark?: { wide: string; narrow: string }; width: number; height: number };
  /** Places the picture where the editor puts its content; the picture is scaled to the frame by default. */
  posterClass?: string;
  alt: string;
  weight: string;
  ready: boolean;
  failed?: boolean;
  className: string;
  children: ReactNode;
}) {
  const frame = useRef<HTMLDivElement>(null);
  const started = useAutoStart(frame);
  return (
    <div>
      <div
        ref={frame}
        data-testid="live"
        data-ready={ready}
        className={`${className} live-frame relative overflow-hidden border border-line`}
      >
        <picture aria-hidden={ready} className={`live-poster absolute inset-0 ${ready ? "opacity-0" : ""}`}>
          {poster.dark && (
            <>
              <source media="(prefers-color-scheme: dark) and (max-width: 47.99rem)" srcSet={poster.dark.narrow} />
              <source media="(prefers-color-scheme: dark)" srcSet={poster.dark.wide} />
            </>
          )}
          <source media="(max-width: 47.99rem)" srcSet={poster.narrow} />
          <img
            src={poster.wide}
            alt={alt}
            width={poster.width}
            height={poster.height}
            fetchPriority="high"
            className={posterClass}
          />
        </picture>
        {started && (
          <div className={`live-editor absolute inset-0 ${ready ? "" : "opacity-0"}`} inert={!ready}>
            <Suspense fallback={null}>{children}</Suspense>
          </div>
        )}
        {!started && (
          <button
            type="button"
            data-testid="start-demo"
            onClick={() => void requestEditor(format)}
            className="absolute inset-0 cursor-pointer"
          >
            <span className="absolute inset-x-0 bottom-0 bg-fg px-4 py-3 text-center text-sm font-[540] text-bg lg:hidden">
              Tap to edit this file
            </span>
            <span className="sr-only lg:not-sr-only lg:absolute lg:right-3 lg:bottom-3 lg:bg-fg lg:px-3 lg:py-1.5 lg:font-mono lg:text-xs lg:text-bg">
              Start the editor
            </span>
          </button>
        )}
      </div>
      <p className={`mt-4 text-[0.8125rem] leading-relaxed text-dim ${format === "docx" ? "min-h-12 md:min-h-6" : ""}`}>
        <span role="status">{ready ? "Live: the real editor is running in your browser." : started && !failed ? "The real editor is loading." : "A picture of the real editor."}</span>{" "}
        {weight}, from this site only.
      </p>
    </div>
  );
}
