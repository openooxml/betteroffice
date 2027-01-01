"use client";

import weights from "@/content/generated/weights.json";
import { useCallback, useEffect, useRef } from "react";
import { ExampleStage, type Saved } from "./ExampleStage";

type Controls = { previous: HTMLButtonElement; next: HTMLButtonElement; status: HTMLSpanElement };
type Start = (element: HTMLElement, controls: Controls) => () => void;
const button = "h-11 cursor-pointer border border-line px-5 hover:border-fg disabled:cursor-default disabled:opacity-50";

function Host({ start, viewer }: { start: Start; viewer: boolean }) {
  const holder = useRef<HTMLDivElement>(null);
  const previous = useRef<HTMLButtonElement>(null);
  const next = useRef<HTMLButtonElement>(null);
  const status = useRef<HTMLSpanElement>(null);

  useEffect(() => {
    const element = document.createElement("div");
    element.style.height = "100%";
    holder.current!.append(element);
    const remove = start(element, { previous: previous.current!, next: next.current!, status: status.current! });
    return () => {
      element.remove();
      queueMicrotask(remove);
    };
  }, [start]);

  return (
    <>
      <div className={viewer ? "flex flex-wrap items-center justify-between gap-2" : "hidden"}>
        <button ref={previous} type="button" className={button} disabled>Previous</button>
        <span ref={status} role="status" className="font-mono text-xs text-ink" />
        <button ref={next} type="button" className={button} disabled>Next</button>
      </div>
      <div ref={holder} className="editor-frame relative h-[clamp(24rem,54vw,40rem)] overflow-hidden bg-white text-black [color-scheme:light]" />
    </>
  );
}

function Grid({ mount, file, receive }: {
  mount: typeof import("./xlsx/mount").mount;
  file: Uint8Array;
  receive: (file: Saved) => void;
}) {
  const start = useCallback((element: HTMLElement) =>
    mount(element, file, bytes => receive({ name: "budget.xlsx", bytes: bytes.slice() })), [mount, file, receive]);
  return <Host start={start} viewer={false} />;
}

export function JavascriptStage({ format }: { format: "xlsx" | "pptx" }) {
  const viewer = format === "pptx";
  return (
    <ExampleStage
      poster={viewer ? {
        wide: { src: "/img/pptx/layouts-and-theme.webp", width: 960, height: 540 },
        narrow: { src: "/img/pptx/layouts-and-theme.webp", width: 960, height: 540 },
        alt: "The workshop welcome slide from the three-slide deck",
      } : {
        wide: { src: "/img/xlsx/editor-wide.webp", width: 2400, height: 1350 },
        narrow: { src: "/img/xlsx/editor-narrow.webp", width: 780, height: 1000 },
        alt: "The dance school budget open in the spreadsheet editor",
      }}
      weight={`${viewer ? `${weights.pptxLean} to ${weights.pptx}` : `${weights.xlsxLean} to ${weights.xlsx}`} MB of Wasm before compression`}
      hint={viewer ? "Use Previous and Next or select a slide in the viewer." : "Change a blue number and press Save to get the workbook below."}
      load={async () => {
        const name = viewer ? "layouts-and-theme.pptx" : "budget.xlsx";
        const response = await fetch(`/samples/${format}/${name}`);
        if (!response.ok) throw new Error("Sample unavailable.");
        const file = new Uint8Array(await response.arrayBuffer());
        if (viewer) {
          const { mount } = await import("./pptx/mount");
          const start: Start = (element, { previous, next, status }) => mount(element, file, previous, next, status);
          return () => <Host start={start} viewer />;
        }
        const { mount } = await import("./xlsx/mount");
        return receive => <Grid mount={mount} file={file} receive={receive} />;
      }}
    />
  );
}
