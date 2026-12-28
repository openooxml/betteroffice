import * as editEngine from '../wasm/engineEdit';

/** Sessions whose document one person has open, which read the links and fields inside tracked changes; the writer reads their source the same way. */
export const fieldsInChangesSessions = new WeakSet<object>();

/**
 * Runs `open` with the engine reading the links and fields inside tracked changes. A shared document leaves them out:
 * it can be open in an earlier version too, which does not read them, and the version that saves takes what the other
 * did not read for deleted.
 */
export function readingFieldsInChanges<T>(open: () => T): T {
  const { read_fields_in_changes: read } = editEngine as { read_fields_in_changes?: (enabled: boolean) => void };
  read?.(true);
  try {
    return open();
  } finally {
    read?.(false);
  }
}
