// What every message between the engine and this package has in common; crates/pptx-edit/src/messages.rs is its
// other end.
import { pooledReader, type PooledSchema } from 'hyperfly/pooled';
import limits from './messageLimits.json';

/** Reads one kind of answer. The reader is compiled for the first one that comes. */
export function answerReader<T>(schema: object): (message: Uint8Array) => T {
  let read: ((message: Uint8Array) => T) | undefined;
  return (message) => (read ??= pooledReader<T>(schema as PooledSchema, { limits }))(message);
}
