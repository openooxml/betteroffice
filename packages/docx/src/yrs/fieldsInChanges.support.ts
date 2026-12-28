import * as editEngine from '../wasm/engineEdit';
import { fieldsInChangesSessions } from './fieldsInChanges';

const read = (editEngine as { read_fields_in_changes?: (enabled: boolean) => void }).read_fields_in_changes;
let reading = false;

/** Sets whether sessions opened from now on read the links and fields inside tracked changes, as the editor does for a document one person has open; the native engine never does. */
export const readFieldsInChanges = read && ((enabled: boolean) => {
  reading = enabled;
  read(enabled);
});

/** Opens `session` the way {@link readFieldsInChanges} set, and saves it that way later. */
export function openedAsSet<T extends object>(session: T): T {
  if (reading) fieldsInChangesSessions.add(session);
  return session;
}
