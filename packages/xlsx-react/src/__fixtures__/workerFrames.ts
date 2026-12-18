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
  return {
    paint,
    onReady(ready: T) { api = ready; wake?.(); },
    async ready() {
      await paint();
      while (!api) {
        if (!callbacks.size) await new Promise<void>((resolve) => { wake = resolve; });
        await paint();
      }
      wake = undefined;
      return api;
    },
  };
}

export function mountedElement(container: HTMLElement, selector: string, restore: (() => void)[]) {
  return new Promise<HTMLElement>((resolve) => {
    const observer = new MutationObserver(check);
    function check() {
      const element = container.querySelector<HTMLElement>(selector);
      if (!element) return;
      observer.disconnect();
      resolve(element);
    }
    observer.observe(container, { childList: true, subtree: true });
    restore.push(() => observer.disconnect());
    check();
  });
}
