/**
 * Autosave for the editors: save through the editor's own save path once the
 * document has been quiet for the host's idle window, and at the latest at the
 * host's cap measured from the first unsaved change.
 *
 * Framework-free and preference-free on purpose. The editor packages own the
 * timer, the state machine and the events; the host decides whether autosave
 * runs at all, how patient it is, whether to hold it back, and what to do with
 * each state. Nothing is persisted here and no chrome is rendered: hosts own
 * both, so a library preference cannot disagree with the host's.
 *
 * The shape follows the WOPI app's session autosave
 * (`apps/wopi/src/session/fileSession.ts`): an idle window from the last change,
 * a hard cap from the first unsaved change, and never two saves in flight.
 *
 * @example
 * const autosave = createAutosaveController({
 *   policy: resolveAutosavePolicy({ idleMs: 2_500, maxMs: 60_000 })!,
 *   save: async () => (await editor.save()).byteLength,
 *   onState: (state) => chip.dataset.state = state,
 * });
 * editor.onDocumentChange((change) => autosave.changed(change.version));
 * window.addEventListener("pagehide", () => void autosave.flush());
 */

/** What autosave is doing, as the host's chrome reports it. */
export type AutosaveState = "idle" | "dirty" | "saving" | "saved" | "error";

/** Detail sent with every {@link AutosaveState}. */
export interface AutosaveInfo {
  /** When the state was entered, in epoch milliseconds. */
  at: number;
  /** Bytes the save wrote; `saved` only. */
  bytes?: number;
  /** Document version of the change that led to this state, when the editor reports one. */
  version?: string;
  /** The failure behind `error`. */
  error?: Error;
  /** Consecutive failed attempts for the current save cycle; `error` only. */
  failures?: number;
}

/**
 * The host's autosave policy, in milliseconds. Every field is optional and
 * clamped to a usable value; `true` enables {@link AUTOSAVE_DEFAULTS}.
 */
export interface AutosavePolicy {
  /** Quiet time after the last change before saving. Defaults to 2000. */
  idleMs?: number;
  /** Longest a change can wait for a quiet moment, measured from the first unsaved change. Defaults to 60000. */
  maxMs?: number;
  /** First retry delay after a failed save; doubles per attempt. Defaults to 2000. */
  retryMs?: number;
  /**
   * Failed attempts per save cycle before autosave stops and leaves the host the
   * `error`; a later change starts a new cycle. A save the editor cannot make yet
   * is postponed at `retryMs` up to the same count, then waits for the next
   * change or for the pause or block to be released. Defaults to 3.
   */
  maxRetries?: number;
}

/** A policy with every field set. */
export interface ResolvedAutosavePolicy {
  idleMs: number;
  maxMs: number;
  retryMs: number;
  maxRetries: number;
}

/** Defaults for `autosave` set to `true`. */
export const AUTOSAVE_DEFAULTS: ResolvedAutosavePolicy = {
  idleMs: 2_000,
  maxMs: 60_000,
  retryMs: 2_000,
  maxRetries: 3,
};

function milliseconds(value: unknown, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value) || value < 0) return fallback;
  return Math.round(value);
}

/**
 * Resolves the `autosave` prop into a policy: `undefined` and `false` turn
 * autosave off (the default, so an editor behaves exactly as it did before),
 * `true` enables the defaults, an object overrides them field by field.
 * Invalid or negative durations fall back to the defaults rather than throw:
 * autosave is opt-in, so a bad value must not stop an editor mounting.
 */
export function resolveAutosavePolicy(
  autosave: boolean | AutosavePolicy | undefined
): ResolvedAutosavePolicy | null {
  if (!autosave) return null;
  if (autosave === true) return { ...AUTOSAVE_DEFAULTS };
  const idleMs = milliseconds(autosave.idleMs, AUTOSAVE_DEFAULTS.idleMs);
  const maxMs = Math.max(idleMs, milliseconds(autosave.maxMs, AUTOSAVE_DEFAULTS.maxMs));
  return {
    idleMs,
    maxMs,
    retryMs: milliseconds(autosave.retryMs, AUTOSAVE_DEFAULTS.retryMs),
    maxRetries: milliseconds(autosave.maxRetries, AUTOSAVE_DEFAULTS.maxRetries),
  };
}

/**
 * Saves the document and reports the bytes written, through the editor's own
 * save path so `onSave` receives the bytes and nothing downloads. Autosave is
 * not a user-initiated save, so a path gated by `onSaveRequest` is not used;
 * resolve `null` when the editor cannot save yet, such as before it is ready,
 * and reject to report a failure the host should retry.
 */
export type AutosaveSave = () => Promise<number | null>;

/** Injectable clock and timers, so tests can own time. */
export interface AutosaveTimers {
  now(): number;
  setTimeout(callback: () => void, ms: number): unknown;
  clearTimeout(handle: unknown): void;
}

/** Timers backed by the platform. */
export const systemAutosaveTimers: AutosaveTimers = {
  now: () => Date.now(),
  setTimeout: (callback, ms) => setTimeout(callback, ms),
  clearTimeout: (handle) => clearTimeout(handle as ReturnType<typeof setTimeout>),
};

export interface AutosaveControllerOptions {
  policy?: ResolvedAutosavePolicy;
  save: AutosaveSave;
  onState?: (state: AutosaveState, info: AutosaveInfo) => void;
  timers?: AutosaveTimers;
}

export interface AutosaveController {
  /** The state last reported to `onState`; `idle` until the first transition. */
  readonly state: AutosaveState;
  /** Reports the initial `idle` state once. Mount-time; safe to call again. */
  start(): void;
  /** Records an unsaved change and (re)arms the timer. */
  changed(version?: string): void;
  /** Saves now when dirty, ignoring the idle window and the pause lock. Never rejects. */
  flush(): Promise<void>;
  /** The host's lock: while paused, changes only mark the document dirty. */
  setPaused(paused: boolean): void;
  /** Whether a change is waiting to be saved; a `beforeunload` guard reads this. */
  hasPendingChanges(): boolean;
  /** Stops the timer for good. A save already in flight still settles, silently. */
  dispose(): void;
}

/**
 * Creates the autosave state machine for one editor. Without a policy it does
 * nothing at all, so a host that never opts in keeps the editor's exact
 * previous behaviour.
 */
export function createAutosaveController({
  policy = AUTOSAVE_DEFAULTS,
  save,
  onState,
  timers = systemAutosaveTimers,
}: AutosaveControllerOptions): AutosaveController {
  let state: AutosaveState = "idle";
  let version: string | undefined;
  /** Start of the current unsaved run, or null when everything is saved. */
  let firstDirtyAt: number | null = null;
  let lastChangeAt = 0;
  let handle: unknown;
  let armed = false;
  let inFlight: Promise<void> | null = null;
  let rerun = false;
  let rerunSince = 0;
  let retryAt = 0;
  let failures = 0;
  let postponements = 0;
  let gaveUp = false;
  let paused = false;
  let disposed = false;
  let announced = false;

  const emit = (next: AutosaveState, info: Omit<AutosaveInfo, "at"> = {}): void => {
    state = next;
    try {
      onState?.(next, { at: timers.now(), ...info });
    } catch (cause) {
      console.error("autosave state listener threw:", cause);
    }
  };

  const clear = (): void => {
    if (!armed) return;
    timers.clearTimeout(handle);
    armed = false;
    handle = undefined;
  };

  const arm = (delay: number): void => {
    clear();
    if (disposed || paused || inFlight || firstDirtyAt === null) return;
    armed = true;
    handle = timers.setTimeout(() => {
      armed = false;
      handle = undefined;
      void attempt();
    }, Math.max(0, delay));
  };

  /** When the next save is due: the idle window from the last change, or the cap from the first. */
  const dueAt = (): number =>
    Math.min(lastChangeAt + policy.idleMs, (firstDirtyAt ?? lastChangeAt) + policy.maxMs);

  const armDue = (): void => {
    if (firstDirtyAt !== null) arm(dueAt() - timers.now());
  };

  async function attempt(flushing = false): Promise<void> {
    if (disposed || inFlight || firstDirtyAt === null) return;
    clear();
    rerun = false;
    const attemptVersion = version;
    let skipped = false;
    const work = Promise.resolve().then(() => {
      if (disposed || (paused && !flushing)) {
        skipped = true;
        return null;
      }
      return save();
    }).then(
      (bytes) => ({ bytes, failure: null as Error | null }),
      (cause: unknown) => ({
        bytes: null as number | null,
        failure: cause instanceof Error ? cause : new Error(String(cause)),
      })
    );
    inFlight = work.then(() => undefined);
    emit("saving");
    const { bytes, failure } = await work;
    inFlight = null;
    if (disposed) return;
    if (skipped) {
      rerun = false;
      emit("dirty", { version });
      if (!paused) armDue();
      return;
    }
    if (failure) {
      if (!rerun) failures += 1;
      const attempts = Math.max(failures, 1);
      emit("error", { error: failure, failures: attempts, version: attemptVersion });
      if (failures > policy.maxRetries) {
        gaveUp = true;
        return;
      }
      const delay = policy.retryMs * 2 ** (attempts - 1);
      retryAt = timers.now() + delay;
      arm(delay);
      return;
    }
    if (bytes === null) {
      // The editor could not save yet: still dirty, and bounded so it cannot spin.
      if (!rerun) postponements += 1;
      emit("dirty", { version });
      gaveUp = postponements > policy.maxRetries;
      if (!gaveUp) arm(policy.retryMs);
      return;
    }
    emit("saved", { bytes, version: attemptVersion });
    failures = 0;
    postponements = 0;
    gaveUp = false;
    if (rerun) {
      rerun = false;
      firstDirtyAt = rerunSince;
      emit("dirty", { version });
      armDue();
      return;
    }
    firstDirtyAt = null;
  }

  const changed = (nextVersion?: string): void => {
    if (disposed) return;
    const now = timers.now();
    if (nextVersion !== undefined) version = nextVersion;
    if (firstDirtyAt === null || gaveUp) firstDirtyAt = now;
    failures = 0;
    postponements = 0;
    gaveUp = false;
    lastChangeAt = now;
    if (inFlight) {
      if (!rerun) rerunSince = now;
      rerun = true;
      return;
    }
    if (state !== "dirty") emit("dirty", nextVersion === undefined ? {} : { version: nextVersion });
    armDue();
  };

  const flush = async (): Promise<void> => {
    if (disposed) return;
    if (firstDirtyAt === null) {
      if (inFlight) await inFlight;
      return;
    }
    if (inFlight) await inFlight;
    await attempt(true);
  };

  const setPaused = (next: boolean): void => {
    if (disposed || paused === next) return;
    paused = next;
    if (paused) {
      clear();
      return;
    }
    if (inFlight) return;
    if (gaveUp && failures <= policy.maxRetries) {
      postponements = 0;
      gaveUp = false;
    }
    if (gaveUp) return;
    if (failures > 0) arm(retryAt - timers.now());
    else armDue();
  };

  return {
    get state() {
      return state;
    },
    start() {
      if (disposed || announced) return;
      announced = true;
      if (state === "idle") emit("idle");
    },
    changed,
    flush,
    setPaused,
    hasPendingChanges: () => firstDirtyAt !== null,
    dispose() {
      if (disposed) return;
      disposed = true;
      clear();
    },
  };
}
