"use client";

import { useEffect, useRef } from "react";
import { DocxEditor, type DocxAsyncEditorProps } from "@betteroffice/docx-react";
import type { DemoStageProps } from "./types";

export default function DocxStage({ file, onReady, onError, onOpen, editor }: DemoStageProps<DocxAsyncEditorProps>) {
  const ready = useRef(onReady);
  useEffect(() => {
    ready.current = onReady;
  });
  useEffect(() => () => ready.current?.(null), [file.id]);

  return (
    <DocxEditor
      key={file.id}
      documentBuffer={file.bytes}
      documentName={file.name}
      showToolbar
      showZoomControl
      onOpen={onOpen}
      onReady={(api) =>
        onReady?.(async () => {
          const saved = await api.save();
          if (!saved) throw new Error("The document could not be saved");
          return new Uint8Array(saved);
        })
      }
      onError={(error, info) => {
        if (info?.recoverable) console.warn(error);
        else onError?.(error.message);
      }}
      {...editor}
    />
  );
}
