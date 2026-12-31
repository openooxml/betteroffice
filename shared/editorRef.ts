import { useLayoutEffect, useMemo, type Ref } from 'react';

function attach<T>(ref: NonNullable<Ref<T>>, api: T): () => void {
  if (typeof ref === 'function') {
    const cleanup = ref(api);
    return typeof cleanup === 'function' ? cleanup : () => { ref(null); };
  }
  ref.current = api;
  return () => { if (ref.current === api) ref.current = null; };
}

function editorRef<T extends object>() {
  let ref: Ref<T> | undefined;
  let current: (() => T) | undefined;
  let detach: (() => void) | undefined;
  function release() {
    const cleanup = detach;
    detach = undefined;
    cleanup?.();
  }
  function bind() {
    const target = ref;
    const get = current;
    if (!target || !get) return;
    const cleanup = attach(target, get());
    if (ref === target && current === get) detach = cleanup;
    else cleanup();
  }
  function connect(next: Ref<T> | undefined) {
    ref = next;
    bind();
    return () => { ref = undefined; release(); };
  }
  /**
   * Gives the API of an opened file to the ref, then to `onReady`; returns what to run when the file closes.
   * An error of the one goes to `report` and leaves the other alone; without `report` it is thrown and nothing stays published.
   */
  function publish(create: () => T, onReady: ((api: T) => void | (() => void)) | undefined, open: () => boolean,
    report?: (error: unknown) => void) {
    release();
    let api: T | undefined;
    const get = () => api ??= create();
    current = get;
    let cleanup: void | (() => void);
    function close() {
      try {
        if (current === get) {
          current = undefined;
          release();
        }
      } finally {
        const dispose = cleanup;
        cleanup = undefined;
        if (typeof dispose === 'function') dispose();
      }
    }
    for (const step of [bind, () => { cleanup = onReady?.(get()); }]) {
      if (!open()) break;
      try { step(); } catch (error) {
        if (!report) { close(); throw error; }
        report(error);
      }
    }
    if (!open()) close();
    return close;
  }
  return { connect, publish };
}

/** Publishes a ready API to the current ref and returns its file cleanup. */
export function useEditorRef<T extends object>(ref: Ref<T> | undefined, file?: unknown) {
  const state = useMemo(() => editorRef<T>(), [file]);
  useLayoutEffect(() => state.connect(ref), [state, ref]);
  return state.publish;
}
