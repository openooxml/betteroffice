import type { FormatConventions } from '../formatLocale';
import { XlsxCommandAdmissionError } from './createXlsxCommandStore';

/** Cell text typed into the in-cell editor or the formula bar and not yet written. */
export interface InputDraft {
  readonly formatConventions?: FormatConventions;
  readonly generation: number;
  readonly sheet: number;
  readonly row: number;
  readonly col: number;
  readonly value: string;
  readonly source: 'cell' | 'formula';
}

/** What a command waits for before it is admitted. */
export interface InputSeal {
  refused?: 'gesture-active';
  /** True once an IME composition in progress ends, false if its input goes away first. */
  composition?: Promise<boolean>;
  restoreFocus?(): void;
}

export interface InputCoordinatorHooks {
  generation(): number;
  /** Lands synchronous input such as an arrow-key burst and ends composition. */
  seal(): InputSeal;
  /** Reads the text the draft's input shows into the draft. */
  sync(): void;
  /** Writes `draft`; false, or a refusal such as a plugin's `XlsxHostRefusalError`, leaves it unwritten. */
  write(draft: InputDraft): boolean | XlsxCommandAdmissionError;
  /** Closes the input of a written draft that is still the live one. */
  close(draft: InputDraft): void;
  /** Shows a rejected draft in its own input when its sheet is active; false otherwise. */
  restore(draft: InputDraft): boolean;
}

/**
 * Orders every input write and the commands admitted after it in one queue.
 * A draft whose write failed stays rejected, at its own cell, until it is
 * written, discarded or superseded by a queued write of that cell; until then
 * every command fails with the code its write was refused with, else `input-failed`.
 */
export interface InputCoordinator {
  readonly draft: InputDraft | null;
  readonly rejected: readonly InputDraft[];
  /** Whether accepted input is queued and not yet written. */
  readonly pending: boolean;
  setDraft(draft: InputDraft | null): void;
  /** Queues an input write; a failure (throw or false) fails the commands behind it. */
  input(write: () => boolean | void | Promise<boolean | void>): Promise<void>;
  /** Commits a finished draft in order; false only when written at once and failed. */
  submit(draft: InputDraft): boolean;
  /** Drops the rejected draft of the same cell and input. */
  discard(draft: InputDraft): void;
  /**
   * Closes the live draft for a synchronous host call: it is written now when
   * nothing is queued, else queued behind that input. False, leaving it open,
   * when it was written at once and refused.
   */
  settle(): boolean;
  /** Runs `operation` once the input accepted before this call is written. */
  runAfterPendingInput<T>(operation: () => T | Promise<T>): Promise<T>;
  /**
   * Abandons the queue of a workbook being closed: input queued behind its unsettled input is
   * dropped, work admitted after it rejects with `document-replaced`, and new input no longer
   * waits on it.
   */
  reset(): void;
}

/** Settles when the workbook whose input is queued is closed. */
function closing(): { closed: Promise<void>; close(): void } {
  let close!: () => void;
  const closed = new Promise<void>((resolve) => {
    close = resolve;
  });
  return { closed, close };
}

function isPromise(value: unknown): value is Promise<unknown> {
  return typeof (value as Promise<unknown> | null)?.then === 'function';
}

function sameCell(a: InputDraft, b: InputDraft): boolean {
  return (
    a.generation === b.generation &&
    a.source === b.source &&
    a.sheet === b.sheet &&
    a.row === b.row &&
    a.col === b.col
  );
}

export function createInputCoordinator(hooks: InputCoordinatorHooks): InputCoordinator {
  let draft: InputDraft | null = null;
  let tail: Promise<void> | null = null;
  let queue = closing();
  let failed = false;
  let sealing = false;
  let sealFailed = false;
  const written = new WeakSet<InputDraft>();
  const refusals = new WeakMap<InputDraft, XlsxCommandAdmissionError>();
  let rejected: readonly InputDraft[] = [];
  const queued: InputDraft[] = [];

  const settleRejected = (target: InputDraft) =>
    (rejected = rejected.filter((entry) => !sameCell(entry, target)));
  const reject = (target: InputDraft) =>
    (rejected = [...rejected.filter((entry) => !sameCell(entry, target)), target]);
  const pruneStale = () => {
    const generation = hooks.generation();
    rejected = rejected.filter((entry) => entry.generation === generation);
  };

  const follow = (work: Promise<unknown>) => {
    const settled = work.then(
      () => undefined,
      () => undefined
    );
    tail = settled;
    void settled.then(() => {
      if (tail !== settled) return;
      tail = null;
      failed = false;
    });
  };

  /** Runs `work` after the queued input, or `dropped` once that input's workbook is closed. */
  const enqueue = <T>(work: () => T | Promise<T>, dropped: () => T): Promise<T> => {
    if (tail) {
      const ahead = tail.then(() => false);
      const next = Promise.race([ahead, queue.closed.then(() => true)]).then((closed) =>
        closed ? dropped() : work()
      );
      follow(next);
      return next;
    }
    let result: T | Promise<T>;
    try {
      result = work();
    } catch (error) {
      failed = false;
      return Promise.reject(error);
    }
    if (isPromise(result)) {
      follow(result);
      return result;
    }
    failed = false;
    return Promise.resolve(result);
  };

  const dropInput = (): void => undefined;
  const replaced = (): never => {
    throw new XlsxCommandAdmissionError('document-replaced');
  };

  const fail = () => {
    failed = true;
    if (sealing) sealFailed = true;
  };

  /** Writes a draft once; later writes of the same draft share that outcome. */
  const writeOnce = (target: InputDraft): boolean => {
    if (written.has(target)) return true;
    const outcome = hooks.write(target);
    if (outcome !== true) {
      if (outcome === false) refusals.delete(target);
      else refusals.set(target, outcome);
      return false;
    }
    written.add(target);
    settleRejected(target);
    return true;
  };

  const blocked = () => {
    pruneStale();
    return rejected.length > 0;
  };

  /** Why work behind a refused write cannot run: the refusal of the oldest rejected draft. */
  const refusal = (draft: InputDraft | undefined = rejected[0]) =>
    (draft && refusals.get(draft)) ?? new XlsxCommandAdmissionError('input-failed');

  /**
   * Writes a finished draft after everything queued before it. It supersedes
   * the refusal of its cell; a refused one stays rejected unless a later
   * queued write of its cell supersedes it in turn.
   */
  const queueWrite = (finished: InputDraft) => {
    settleRejected(finished);
    queued.push(finished);
    void enqueue(() => {
      queued.splice(queued.indexOf(finished), 1);
      if (finished.generation !== hooks.generation() || writeOnce(finished)) return;
      failed = true;
      if (queued.some((entry) => sameCell(entry, finished))) return;
      reject(finished);
      if (draft === null && hooks.restore(finished)) draft = finished;
    }, dropInput);
  };

  const writeSealed = (sealed: InputDraft | null, generation: number) => {
    if (hooks.generation() !== generation) throw new XlsxCommandAdmissionError('document-replaced');
    if (blocked()) throw refusal();
    if (failed) throw new XlsxCommandAdmissionError('input-failed');
    if (!sealed || sealed.generation !== generation) return;
    if (!writeOnce(sealed)) {
      failed = true;
      reject(sealed);
      throw refusal(sealed);
    }
    if (draft === sealed) {
      draft = null;
      hooks.close(sealed);
    }
  };

  return {
    get draft() {
      return draft;
    },
    get rejected() {
      return rejected;
    },
    get pending() {
      return tail !== null;
    },
    setDraft(next) {
      draft = next;
    },
    input(write) {
      return enqueue(() => {
        const settle = (ok: boolean | void) => {
          if (ok === false) fail();
        };
        let result: boolean | void | Promise<boolean | void>;
        try {
          result = write();
        } catch {
          result = false;
        }
        return isPromise(result) ? result.then(settle, () => settle(false)) : settle(result);
      }, dropInput);
    },
    submit(finished) {
      if (draft === finished) draft = null;
      if (!tail) {
        if (finished.generation !== hooks.generation()) return true;
        if (writeOnce(finished)) return true;
        reject(finished);
        draft = finished;
        return false;
      }
      queueWrite(finished);
      return true;
    },
    discard(target) {
      settleRejected(target);
    },
    settle() {
      const current = draft;
      if (!current) return true;
      if (current.generation !== hooks.generation()) {
        draft = null;
        return true;
      }
      if (tail) {
        draft = null;
        hooks.close(current);
        queueWrite(current);
        return true;
      }
      if (!writeOnce(current)) return false;
      if (draft === current) {
        draft = null;
        hooks.close(current);
      }
      return true;
    },
    runAfterPendingInput(operation) {
      if (blocked()) return Promise.reject(refusal());
      sealing = true;
      sealFailed = false;
      let seal: InputSeal;
      try {
        seal = hooks.seal();
      } finally {
        sealing = false;
      }
      if (seal.refused) return Promise.reject(new XlsxCommandAdmissionError(seal.refused));
      if (sealFailed) return Promise.reject(new XlsxCommandAdmissionError('input-failed'));
      const generation = hooks.generation();
      const composition = seal.composition;
      if (composition) {
        const composed = composition.then((ended) => {
          if (!ended) return undefined;
          hooks.sync();
          return draft;
        });
        return enqueue(async () => {
          const sealed = await composed;
          if (sealed === undefined) throw new XlsxCommandAdmissionError('input-failed');
          writeSealed(sealed, generation);
          return operation();
        }, replaced);
      }
      hooks.sync();
      const sealed = draft;
      return enqueue(() => {
        writeSealed(sealed, generation);
        return operation();
      }, replaced);
    },
    reset() {
      queue.close();
      queue = closing();
      tail = null;
      failed = false;
    },
  };
}
