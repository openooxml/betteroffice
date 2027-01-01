"use client";

import { XlsxEditor, type XlsxAsyncEditorProps } from "@betteroffice/xlsx-react";
import type { DemoStageProps } from "./types";

export default function XlsxStage({ file, onReady, onError, editor }: DemoStageProps<XlsxAsyncEditorProps>) {
  return (
    <XlsxEditor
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
