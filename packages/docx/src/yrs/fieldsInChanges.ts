import * as editEngine from '../wasm/engineEdit';

/** Sessions whose document one person has open, which read the links and fields inside tracked changes; the writer reads their source the same way. */
export const fieldsInChangesSessions = new WeakSet<object>();

const engine = editEngine as { read_fields_in_changes?: (enabled: boolean) => void };

/** Whether the loaded engine can read them; the native one and one from an earlier version can not. */
export function engineReadsFieldsInChanges(): boolean {
  try {
    engine.read_fields_in_changes?.(false);
    return engine.read_fields_in_changes !== undefined;
  } catch {
    return false;
  }
}

/**
 * Runs `open` with the engine reading the links and fields inside tracked changes. A shared document leaves them out:
 * it can be open in an earlier version too, which does not read them, and the version that saves takes what the other
 * did not read for deleted. Never hand the state of a document read this way to somebody else, not even in this
 * version: the two save different files.
 */
export function readingFieldsInChanges<T>(open: () => T): T {
  engine.read_fields_in_changes?.(true);
  try {
    return open();
  } finally {
    engine.read_fields_in_changes?.(false);
  }
}
