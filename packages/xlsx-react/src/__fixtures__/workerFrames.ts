export function workerFrames<T>(act: typeof import('@testing-library/react').act, restore: (() => void)[]) {
  const callbacks = new Map<number, FrameRequestCallback>();
  const raf = globalThis.requestAnimationFrame;
  const cancel = globalThis.cancelAnimationFrame;
  let next = 0;
  let api: T | undefined;
  const controller = new AbortController();
  const { signal } = controller;
  const waiters = new Set<() => void>();
  function notify() {
    for (const wake of waiters) wake();
    waiters.clear();
  }
  signal.addEventListener('abort', notify);
  globalThis.requestAnimationFrame = (callback) => {
    callbacks.set(++next, callback);
    notify();
    return next;
  };
  globalThis.cancelAnimationFrame = (id) => { callbacks.delete(id); };
  restore.push(() => {
    globalThis.requestAnimationFrame = raf;
    globalThis.cancelAnimationFrame = cancel;
    callbacks.clear();
  });
  let painting: Promise<void> | undefined;
  async function paintFrame() {
    await act(async () => {
      const pending = [...callbacks.values()];
      callbacks.clear();
      for (const callback of pending) callback(0);
    });
  }
  function paint() {
    return painting ??= paintFrame().finally(() => { painting = undefined; });
  }
  async function when<R>(read: () => R | undefined, describe: () => string, withFrames = false) {
    for (;;) {
      if (signal.aborted) {
        if (signal.reason === 'cleanup') throw new Error(`Stopped waiting for ${describe()}`);
        throw signal.reason;
      }
      const value = read();
      if (value !== undefined) return value;
      if (!withFrames || !callbacks.size) await new Promise<void>((resolve) => waiters.add(resolve));
      if (withFrames && !signal.aborted) await paint();
    }
  }
  function until<R>(read: () => R | undefined, what: string) {
    return when(read, () => what, true);
  }
  return {
    paint, until, when, notify,
    abort() { controller.abort('cleanup'); },
    onError(error: Error) { controller.abort(error); },
    onReady(ready: T) { api = ready; notify(); },
    async ready() {
      await paint();
      return until(() => api, 'worker editor onReady');
    },
    async mountedElement(container: HTMLElement, selector: string) {
      const observer = new MutationObserver(notify);
      observer.observe(container, { childList: true, subtree: true, attributes: true });
      try {
        return await until(() => container.querySelector<HTMLElement>(selector) ?? undefined, selector);
      } finally { observer.disconnect(); }
    },
  };
}
