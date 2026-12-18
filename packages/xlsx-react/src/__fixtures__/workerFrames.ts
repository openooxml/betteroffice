export function workerFrames<T>(act: typeof import('@testing-library/react').act, restore: (() => void)[]) {
  const callbacks = new Map<number, FrameRequestCallback>();
  const raf = globalThis.requestAnimationFrame;
  const cancel = globalThis.cancelAnimationFrame;
  let next = 0;
  let wake: (() => void) | undefined;
  let api: T | undefined;
  globalThis.requestAnimationFrame = (callback) => {
    callbacks.set(++next, callback);
    wake?.();
    return next;
  };
  globalThis.cancelAnimationFrame = (id) => { callbacks.delete(id); };
  restore.push(() => {
    globalThis.requestAnimationFrame = raf;
    globalThis.cancelAnimationFrame = cancel;
    callbacks.clear();
    wake = undefined;
  });
  async function paint() {
    await act(async () => {
      const pending = [...callbacks.values()];
      callbacks.clear();
      for (const callback of pending) callback(0);
    });
  }
  async function until<R>(read: () => R | undefined, subscribe?: (notify: () => void) => () => void) {
    const stop = subscribe?.(() => wake?.());
    if (stop) restore.push(stop);
    try {
      for (;;) {
        const value = read();
        if (value !== undefined) return value;
        if (!callbacks.size) await new Promise<void>((resolve) => { wake = resolve; });
        await paint();
      }
    } finally {
      wake = undefined;
      stop?.();
    }
  }
  return {
    paint, until,
    onReady(ready: T) { api = ready; wake?.(); },
    async ready() {
      await paint();
      return until(() => api);
    },
    mountedElement(container: HTMLElement, selector: string) {
      return until(() => container.querySelector<HTMLElement>(selector) ?? undefined, (notify) => {
        const observer = new MutationObserver(notify);
        observer.observe(container, { childList: true, subtree: true, attributes: true });
        return () => observer.disconnect();
      });
    },
  };
}
