import * as editEngine from '../wasm/engineEdit';

/** Sets whether sessions opened from now on read the links and fields inside tracked changes, as a document opened alone does; the native engine never does. */
export const readFieldsInChanges = (editEngine as { read_fields_in_changes?: (enabled: boolean) => void }).read_fields_in_changes;
