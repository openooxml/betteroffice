"use client";

import { useSyncExternalStore } from "react";
import type { DocxEditorRef } from "@betteroffice/docx-react";
import type { XlsxAsyncEditorApi } from "@betteroffice/xlsx-react";
import type { PptxAsyncEditorApi } from "@betteroffice/pptx-react";
import type { SiteKey } from "@/lib/sites";

export interface Editors {
  docx: DocxEditorRef;
  xlsx: XlsxAsyncEditorApi;
  pptx: PptxAsyncEditorApi;
}

type State = { [K in SiteKey]?: Editors[K] };

export const agreementSources = new WeakMap<DocxEditorRef, Uint8Array>();

let live: State = {};
let wanted = false;
const listeners = new Set<() => void>();
const emit = () => listeners.forEach((listener) => listener());
const subscribe = (listener: () => void) => {
  listeners.add(listener);
  return () => void listeners.delete(listener);
};

/** The hero publishes its editor here once the file is on screen, and null when it closes. */
export function publishEditor<K extends SiteKey>(format: K, api: Editors[K] | null) {
  live = { ...live, [format]: api ?? undefined };
  emit();
}

export function useEditor<K extends SiteKey>(format: K): Editors[K] | null {
  return useSyncExternalStore(subscribe, () => (live[format] as Editors[K] | undefined) ?? null, () => null);
}

/** True once a visitor asked for the editor from anywhere on the page. */
export function useWanted(): boolean {
  return useSyncExternalStore(subscribe, () => wanted, () => false);
}

/**
 * Starts the page's editor if it is not running yet, and waits for it. The editor comes in a box,
 * because a promise would probe it for `then`, which the Word editor refuses.
 */
export function requestEditor<K extends SiteKey>(format: K): Promise<{ editor: Editors[K] }> {
  wanted = true;
  emit();
  const pending = new Promise<{ editor: Editors[K] }>((resolve, reject) => {
    const check = () => {
      const editor = live[format];
      if (!editor) return;
      clearTimeout(timer);
      listeners.delete(check);
      resolve({ editor: editor as Editors[K] });
    };
    const timer = setTimeout(() => {
      listeners.delete(check);
      reject(new Error("The editor did not start. Try again."));
    }, 30_000);
    listeners.add(check);
    check();
  });
  void pending.catch(() => {});
  return pending;
}
