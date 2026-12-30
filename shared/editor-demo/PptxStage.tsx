"use client";

import { PptxEditor, type PptxAsyncEditorProps } from "@betteroffice/pptx-react";
import type { DemoStageProps } from "./types";

export default function PptxStage({ file, onReady, onError, editor }: DemoStageProps<PptxAsyncEditorProps>) {
  return (
    <PptxEditor
      key={file.id}
      file={file.bytes}
      fileName={file.name}
      onReady={(api) => {
        onReady?.(() => api.save());
        return () => onReady?.(null);
      }}
      onError={(error) => onError?.(error.message)}
      {...editor}
    />
  );
}
