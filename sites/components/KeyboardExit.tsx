"use client";

import { useEffect, useState } from "react";

function focusOutside(editor: Element, backwards: boolean) {
  const direction = backwards ? Node.DOCUMENT_POSITION_PRECEDING : Node.DOCUMENT_POSITION_FOLLOWING;
  const controls = Array.from(document.querySelectorAll<HTMLElement>(
    'a[href], button, input, select, textarea, summary, [tabindex], [contenteditable="true"]',
  ));
  if (backwards) controls.reverse();
  for (const control of controls) {
    if (!(editor.compareDocumentPosition(control) & direction) || editor.contains(control) || control.contains(editor)) continue;
    if (control.tabIndex < 0 || control.matches(":disabled") || control.closest("[inert], [hidden]")) continue;
    control.focus();
    if (document.activeElement === control) return true;
  }
  return false;
}

/** Takes the typing for the Word editor, but stands at the end of the page. */
const FREE_FIELD = 'body > [data-testid="yrs-input"]';

/** The editors use Tab themselves. After Escape the next Tab moves on instead, and a hint says so to whoever is stuck. */
export function KeyboardExit() {
  const [stuck, setStuck] = useState(false);

  useEffect(() => {
    let leaving: Element | null = null;
    let check: ReturnType<typeof setTimeout>;
    let timer: ReturnType<typeof setTimeout>;
    const focusedEditor = () => {
      const active = document.activeElement;
      if (active?.matches(FREE_FIELD)) {
        return document.querySelector(`[data-docx-input="${CSS.escape(active.id)}"]`)?.closest(".docx-editor");
      }
      return active?.closest('.docx-editor, [data-testid="pptx-worker-editor"]') ??
        active?.closest('[data-docx-worker-editor], .editor-frame [role="application"]');
    };
    const moved = () => {
      if ((focusedEditor() ?? null) !== leaving) leaving = null;
      setStuck(false);
    };
    const listen = (event: KeyboardEvent) => {
      const editor = focusedEditor() ?? null;
      if (!editor) {
        leaving = null;
        return;
      }
      if (event.key === "Escape") leaving = editor;
      else if (event.key === "Tab") {
        const exit = leaving === editor;
        leaving = null;
        if (exit) {
          event.stopImmediatePropagation();
          clearTimeout(check);
          if (focusOutside(editor, event.shiftKey)) event.preventDefault();
          setStuck(false);
          return;
        }
        const before = document.activeElement;
        clearTimeout(check);
        check = setTimeout(() => {
          if (before === document.body || document.activeElement !== before) return setStuck(false);
          setStuck(true);
          clearTimeout(timer);
          timer = setTimeout(() => setStuck(false), 6000);
        });
      } else if (event.key !== "Shift") leaving = null;
    };
    const onward = (event: KeyboardEvent) => {
      if (event.key !== "Tab" || event.defaultPrevented || !document.activeElement?.matches(FREE_FIELD)) return;
      const editor = focusedEditor();
      if (editor && focusOutside(editor, event.shiftKey)) event.preventDefault();
    };
    window.addEventListener("keydown", listen, { capture: true });
    window.addEventListener("keydown", onward);
    window.addEventListener("focusin", moved);
    return () => {
      window.removeEventListener("keydown", listen, { capture: true });
      window.removeEventListener("keydown", onward);
      window.removeEventListener("focusin", moved);
      clearTimeout(check);
      clearTimeout(timer);
    };
  }, []);

  return (
    <p role="status" className="pointer-events-none fixed inset-x-0 bottom-4 z-50 mx-auto w-fit bg-fg px-4 py-2 text-sm text-bg empty:hidden">
      {stuck && "Tab works inside the editor. Press Escape, then Tab, to leave it."}
    </p>
  );
}
