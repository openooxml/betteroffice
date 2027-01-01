import { useEffect, useInsertionEffect, useLayoutEffect, useState, type DependencyList, type EffectCallback } from 'react';

function documentLife() {
  let committed: DependencyList | undefined;
  let live: { deps: DependencyList | undefined; cleanup?: ReturnType<EffectCallback> } | undefined;
  let gone = false;
  let away = false;
  function end() {
    const run = live;
    live = undefined;
    run?.cleanup?.();
  }
  const pause = () => { if (gone || live?.deps !== committed) end(); };
  return {
    commit(deps: DependencyList) { committed = deps; },
    start(effect: EffectCallback) {
      away = false;
      pause();
      if (!live) {
        live = { deps: committed };
        live.cleanup = effect();
      }
      return pause;
    },
    unmount() { gone = true; },
    /** An editor that goes while it is hidden gets no other clean-up; StrictMode starts again before the microtask. */
    leave() {
      away = true;
      queueMicrotask(() => { if (away) end(); });
    },
  };
}

function useDocumentLife(deps: DependencyList) {
  const [life] = useState(documentLife);
  useInsertionEffect(() => life.commit(deps), deps);
  // Cleaned up before the layout effects of an editor that goes, and never when a Suspense boundary hides it.
  useInsertionEffect(() => life.unmount, [life]);
  useEffect(() => life.leave, [life]);
  return life;
}

/**
 * `useLayoutEffect` for what an open document lives on. React also cleans up layout effects when a Suspense boundary hides the
 * editor for a while; this one ends when `deps` change or the editor unmounts, and goes on when the editor is shown again.
 */
export function useDocumentLayoutEffect(effect: EffectCallback, deps: DependencyList) {
  const life = useDocumentLife(deps);
  useLayoutEffect(() => life.start(effect), deps);
}

/** `useDocumentLayoutEffect` that starts after paint, as `useEffect` does. */
export function useDocumentEffect(effect: EffectCallback, deps: DependencyList) {
  const life = useDocumentLife(deps);
  useEffect(() => life.start(effect), deps);
}
