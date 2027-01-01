"use client";

import { Suspense, lazy, useCallback, useEffect, useState } from "react";
import type { ComponentType } from "react";
import type { FontSource } from "@betteroffice/fonts/options";
import type { DemoStageProps, SaveFile } from "../../../shared/editor-demo/types";
import { useDemoFile } from "../../../shared/editor-demo/useDemoFile";
import { mayStartAlone } from "@/components/live/useAutoStart";
import { fileProblem } from "@/lib/file-problem";
import type { SiteKey } from "@/lib/sites";

type StageProps = Omit<DemoStageProps<never>, "editor">;

const FONTS = { bundled: { packs: ["latin", "intl", "cjk"] } } satisfies FontSource;

const small = () => window.innerWidth < 640;

const withLocalFonts = (load: () => Promise<ComponentType<StageProps>>) =>
  lazy(async () => {
    const { configureFontCdn } = await import("@betteroffice/fonts");
    configureFontCdn({ baseUrl: false, remote: "off" });
    return { default: await load() };
  });

const STAGES: Record<SiteKey, ComponentType<StageProps>> = {
  pptx: withLocalFonts(async () => {
    const { default: Stage } = await import("../../../shared/editor-demo/PptxStage");
    const editor = { fontSource: FONTS, style: { height: "100%" } };
    return (props) => <Stage {...props} editor={editor} />;
  }),
  xlsx: withLocalFonts(async () => {
    const { default: Stage } = await import("../../../shared/editor-demo/XlsxStage");
    const editor = { fontSource: FONTS, style: { height: "100%" }, showSheetHeaders: true, initialZoom: small() ? 0.7 : 1 };
    return (props) => <Stage {...props} editor={editor} />;
  }),
  docx: withLocalFonts(async () => {
    const [{ default: Stage }] = await Promise.all([
      import("../../../shared/editor-demo/DocxStage"),
      import("@betteroffice/docx-react/styles.css"),
    ]);
    const editor = {
      fontSource: FONTS,
      author: "You",
      trackedChanges: { appearance: "word" as const, display: small() ? ("dots" as const) : ("cards" as const) },
      initialZoom: small() ? 0.5 : window.innerWidth < 900 ? undefined : 0.85,
    };
    return (props) => <Stage {...props} editor={editor} />;
  }),
};

const shape =
  "inline-flex h-10 cursor-pointer items-center border px-4 text-sm font-[560] tracking-[-0.005em] no-underline transition-colors disabled:cursor-default disabled:opacity-40";
const button = `${shape} border-line text-fg hover:border-fg`;
const primary = `${shape} border-fg bg-fg text-bg hover:bg-transparent hover:text-fg focus-within:outline-1 focus-within:outline-offset-3`;

const WEIGHT: Record<SiteKey, string> = { docx: "12 MB", xlsx: "4 MB", pptx: "4 MB" };

export interface Sample {
  file: string;
  label: string;
}

export function EditorHost({
  format,
  samples,
  start,
  className,
}: {
  format: SiteKey;
  samples: Sample[];
  start?: string;
  className: string;
}) {
  const { file, error, setError, openUrl, openFile } = useDemoFile();
  const [ready, setReady] = useState<{ id: number; save: SaveFile } | null>(null);
  const [waiting, setWaiting] = useState(false);
  const [dragging, setDragging] = useState(false);
  const Stage = STAGES[format];
  const save = file && ready?.id === file.id ? ready.save : null;
  const shown = save !== null || error !== null;

  const first = samples.find((sample) => sample.file === start) ?? samples[0];
  const [retry, setRetry] = useState(first.file);
  const openSample = useCallback(
    (name: string) => {
      setRetry(name);
      setWaiting(false);
      return openUrl(`/samples/${format}/${name}`, name);
    },
    [format, openUrl],
  );

  useEffect(() => {
    const asked = new URLSearchParams(window.location.search).get("file");
    const linked = samples.find((sample) => sample.file === `${asked}.${format}`);
    if (linked || mayStartAlone()) void openSample((linked ?? first).file);
    else setWaiting(true);
  }, [first, format, openSample, samples]);

  const download = async () => {
    if (!save || !file) return;
    try {
      const url = URL.createObjectURL(new Blob([(await save()) as BlobPart]));
      const link = document.createElement("a");
      link.href = url;
      link.download = file.name;
      link.click();
      setTimeout(() => URL.revokeObjectURL(url), 10_000);
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : String(cause));
    }
  };

  return (
    <div>
      <div className="flex flex-wrap items-center gap-2 pb-3">
        <label className={primary}>
          <input
            type="file"
            accept={`.${format}`}
            className="sr-only"
            data-testid="open-file"
            onChange={(event) => {
              const picked = event.target.files?.[0];
              if (picked) void openFile(picked);
              event.target.value = "";
            }}
          />
          Open your .{format} file
        </label>
        <button type="button" className={button} disabled={!save} onClick={() => void download()}>
          Save a copy
        </button>
        {samples.length > 1 && (
          <select
            aria-label="Sample files"
            className={`${button} bg-bg max-w-full`}
            value={samples.some((sample) => sample.file === file?.name) ? file!.name : ""}
            onChange={(event) => void openSample(event.target.value)}
          >
            <option value="" disabled>
              {file ? "Your file" : "Choose a sample"}
            </option>
            {samples.map((sample) => (
              <option key={sample.file} value={sample.file}>
                {sample.label}
              </option>
            ))}
          </select>
        )}
        <span className="min-w-0 truncate font-mono text-xs text-dim" data-testid="file-name">
          {file?.name}
        </span>
      </div>
      {error && (
        <p role="alert" className="mb-3 flex items-start justify-between gap-4 border border-fg px-4 py-3 text-sm">
          {error}
          <button type="button" className="cursor-pointer font-mono text-xs underline" onClick={() => save ? setError(null) : void openSample(retry)}>
            {save ? "Close" : "Try again"}
          </button>
        </p>
      )}
      <div
        className={`${className} editor-frame relative overflow-hidden border bg-white text-black [color-scheme:light] ${dragging ? "border-fg" : "border-line"}`}
        data-testid="editor"
        data-ready={save ? "true" : "false"}
        onDragOver={(event) => {
          event.preventDefault();
          setDragging(true);
        }}
        onDragLeave={() => setDragging(false)}
        onDrop={(event) => {
          event.preventDefault();
          setDragging(false);
          const dropped = event.dataTransfer.files[0];
          if (dropped) void openFile(dropped);
        }}
      >
        {!shown && !(waiting && !file) && <Loading />}
        {waiting && !file && !error && (
          <button type="button" data-testid="start-editor" className="absolute inset-0 flex cursor-pointer flex-col" onClick={() => void openSample(first.file)}>
            <picture>
              <source media="(max-width: 47.99rem)" srcSet={`/img/${format}/editor-narrow.webp`} />
              <img src={`/img/${format}/editor-wide.webp`} alt="" className="h-auto w-full lg:h-full lg:object-cover lg:object-left-top" />
            </picture>
            <span className="absolute inset-x-0 bottom-0 bg-[#111] px-4 py-3 text-center text-sm font-[540] text-white">
              Start the editor with a sample
              <span className="block font-mono text-[0.6875rem] font-normal opacity-80">about {WEIGHT[format]} to load</span>
            </span>
          </button>
        )}
        {file && (
          <div className={`h-full ${shown ? "" : "invisible"}`}>
            <Suspense fallback={null}>
              <Stage
                file={file}
                onOpen={(picked) => void openFile(picked)}
                onReady={(next) =>
                  setReady((now) => (next ? { id: file.id, save: next } : now?.id === file.id ? null : now))
                }
                onError={(message) => setError(fileProblem(message, format))}
              />
            </Suspense>
          </div>
        )}
      </div>
    </div>
  );
}

function Loading() {
  return (
    <p role="status" className="absolute inset-0 z-10 grid place-items-center font-mono text-xs text-[#5c5c5c]">
      Loading the editor
    </p>
  );
}
