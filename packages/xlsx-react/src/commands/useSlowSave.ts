import { useCallback, useLayoutEffect, useRef, useState } from 'react';

const SLOW_SAVE_MS = 30_000;

/** Whether a watched save takes long. Forgets all of them once `owner` or `error` changes. */
export function useSlowSave(owner: object | null, error: Error | null): [slow: boolean, watch: (save: Promise<unknown>) => void] {
  const [slow, setSlow] = useState(false);
  const saves = useRef(new Map<Promise<unknown>, { timer: ReturnType<typeof setTimeout>; slow: boolean }>());
  useLayoutEffect(() => () => {
    for (const { timer } of saves.current.values()) clearTimeout(timer);
    saves.current.clear();
    setSlow(false);
  }, [owner, error]);
  const watch = useCallback((save: Promise<unknown>) => {
    const running = saves.current;
    if (running.has(save)) return;
    const entry = { slow: false, timer: setTimeout(() => { entry.slow = true; setSlow(true); }, SLOW_SAVE_MS) };
    running.set(save, entry);
    const finish = () => {
      if (running.get(save) !== entry) return;
      clearTimeout(entry.timer);
      running.delete(save);
      setSlow([...running.values()].some((other) => other.slow));
    };
    void save.then(finish, finish);
  }, []);
  return [slow, watch];
}
