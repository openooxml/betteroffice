import { useInsertionEffect, useLayoutEffect, useRef } from "react";
import { useDocumentLayoutEffect } from "../documentEffect";
import {
  AUTOSAVE_DEFAULTS,
  createAutosaveController,
  resolveAutosavePolicy,
  type AutosaveController,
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
   * Omitting it keeps the editor's behaviour exactly as it is without
   * autosave. `false` pauses: changes stay dirty and are saved once it is
   * truthy again. `true` enables the defaults; pass an object to choose
   * `idleMs`, `maxMs`, `retryMs` and `maxRetries`.
   */
  autosave?: boolean | AutosavePolicy;
  /** Receives every autosave transition, for host chrome such as a status chip. */
  onSaveState?: (state: AutosaveState, info: AutosaveInfo) => void;
}

export interface UseAutosaveOptions extends AutosaveProps {
  /**
   * Saves through the editor's own save path and returns the bytes written.
   * Resolve `null` while the editor cannot save yet; reject on failure.
   */
  save: () => Promise<number | null>;
  /** True while the editor cannot save, such as when read-only or without `onSave`; changes are held as when paused. */
  blocked?: boolean;
  /** Calls back with the version of every committed change; returns the unsubscribe. */
  subscribe: (changed: (version: string) => void) => () => void;
  /** The current version, compared with `opened` when autosave starts on a document. */
  version?: () => string | undefined;
  /** The version the document opened at. */
  opened?: string;
}

/**
 * Runs autosave for one document while mounted: a single controller reads the
 * latest policy whenever it schedules, and a new `document` identity starts
 * over without saving what the previous document left pending.
 */
export function useAutosave(options: UseAutosaveOptions, document?: unknown): void {
  const latest = useRef(options);
  const policy = useRef({ ...AUTOSAVE_DEFAULTS });
  // Only a committed render may choose where a pending save goes.
  useInsertionEffect(() => {
    latest.current = options;
    Object.assign(policy.current, resolveAutosavePolicy(options.autosave));
  });
  const paused = !options.autosave || Boolean(options.blocked);
  const controller = useRef<AutosaveController | null>(null);

  useDocumentLayoutEffect(() => {
    const created = createAutosaveController({
      policy: policy.current,
      save: () => latest.current.save(),
      onState: (state, info) => latest.current.onSaveState?.(state, info),
    });
    controller.current = created;
    created.setPaused(!latest.current.autosave || Boolean(latest.current.blocked));
    created.start();
    const stop = latest.current.subscribe((version) => created.changed(version));
    const { opened } = latest.current;
    const current = latest.current.version?.();
    if (opened !== undefined && current !== undefined && current !== opened) created.changed(current);
    return () => {
      stop();
      controller.current = null;
      created.dispose();
    };
  }, [document]);

  useLayoutEffect(() => {
    controller.current?.setPaused(paused);
  }, [paused]);
}
