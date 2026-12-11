import { useCallback, useLayoutEffect, useMemo, useRef } from "react";
import {
  createAutosaveController,
  resolveAutosavePolicy,
  type AutosaveInfo,
  type AutosavePolicy,
  type AutosaveState,
} from "./autosave";

/**
 * The props every editor accepts when it offers autosave. The library owns the
 * timer and the events; the host owns the policy, the lock and any chrome.
 */
export interface AutosaveProps {
  /**
   * Saves after the host's quiet period, through the editor's own `save()`.
   * Omitting it, or `false`, keeps the editor's behaviour exactly as it is
   * without autosave: no timer and no writes. `true` enables the defaults;
   * pass an object to choose `idleMs`, `maxMs`, `retryMs` and `maxRetries`.
   */
  autosave?: boolean | AutosavePolicy;
  /**
   * The host's autosave lock, for example while the app is offline or the
   * document is known to be unsaved-elsewhere. While true, changes mark the
   * document dirty and nothing is saved; releasing it saves the pending change.
   */
  autosavePaused?: boolean;
  /** Receives every autosave transition, for host chrome such as a status chip. */
  onSaveState?: (state: AutosaveState, info: AutosaveInfo) => void;
}

export interface UseAutosaveOptions extends AutosaveProps {
  /**
   * Saves through the editor's own save path and returns the bytes written.
   * Resolve `null` while the editor cannot save yet; reject on failure.
   */
  save: () => Promise<number | null>;
}

/** The autosave handles an editor wires to its own change signal. */
export interface AutosaveHandle {
  /** Reports a committed change; `version` is echoed back in each event. */
  changed(version?: string): void;
  /** Saves now when dirty, for a host flush on `pagehide` or before closing. */
  flush(): Promise<void>;
  /** Whether a change is waiting; a `beforeunload` guard reads this. */
  hasPendingChanges(): boolean;
}

/** A handle that does nothing, for an editor with autosave off. */
const INERT: AutosaveHandle = {
  changed: () => {},
  flush: () => Promise.resolve(),
  hasPendingChanges: () => false,
};

export function useAutosave({ autosave, autosavePaused, onSaveState, save }: UseAutosaveOptions, source?: unknown): AutosaveHandle {
  const policy = resolveAutosavePolicy(autosave);
  const key = policy
    ? `${policy.idleMs}:${policy.maxMs}:${policy.retryMs}:${policy.maxRetries}`
    : null;
  const policyRef = useRef(policy);
  policyRef.current = policy;
  const saveRef = useRef(save);
  saveRef.current = save;
  const stateRef = useRef(onSaveState);
  stateRef.current = onSaveState;
  const pausedRef = useRef(autosavePaused ?? false);
  pausedRef.current = autosavePaused ?? false;
  const controller = useRef<ReturnType<typeof createAutosaveController> | null>(null);
  const pending = useRef<{ source: unknown; version: string | undefined } | null>(null);
  const version = useRef<string | undefined>(undefined);
  const saving = useRef(new Map<unknown, Promise<number | null>>());

  useLayoutEffect(() => {
    const previous = pending.current;
    pending.current = null;
    version.current = undefined;
    const resolved = policyRef.current;
    if (!resolved) return;
    const created = createAutosaveController({
      policy: resolved,
      save: async () => {
        const previousSave = saving.current.get(source);
        if (previousSave) await previousSave.catch(() => null);
        if (controller.current !== created) return null;
        const work = saveRef.current();
        saving.current.set(source, work);
        try { return await work; }
        finally { saving.current.delete(source); }
      },
      onState: (state, info) => stateRef.current?.(state, info),
    });
    created.setPaused(pausedRef.current);
    controller.current = created;
    if (previous && Object.is(previous.source, source)) {
      version.current = previous.version;
      created.changed(previous.version);
    }
    created.start();
    return () => {
      if (created.hasPendingChanges()) pending.current = { source, version: version.current };
      controller.current = null;
      created.dispose();
    };
  }, [key, source]);

  useLayoutEffect(() => {
    controller.current?.setPaused(autosavePaused ?? false);
  }, [autosavePaused, key]);

  const changed = useCallback((nextVersion?: string) => {
    if (!controller.current) return;
    if (nextVersion !== undefined) version.current = nextVersion;
    controller.current.changed(nextVersion);
  }, []);
  const flush = useCallback(() => controller.current?.flush() ?? Promise.resolve(), []);
  const hasPendingChanges = useCallback(() => controller.current?.hasPendingChanges() ?? false, []);

  return useMemo<AutosaveHandle>(
    () => (key === null ? INERT : { changed, flush, hasPendingChanges }),
    [key, changed, flush, hasPendingChanges]
  );
}
