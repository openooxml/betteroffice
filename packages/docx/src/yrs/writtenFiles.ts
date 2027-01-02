import { sha256 } from '../../../../shared/sha256';

const written = new WeakMap<object, Set<string>>();

/** Digests of the files saved from `session`, whose paragraphs it knows by their IDs. */
export function writtenFiles(session: object): Set<string> {
  let files = written.get(session);
  if (!files) written.set(session, files = new Set());
  return files;
}

export function fileDigest(file: ArrayBufferLike): Promise<string> {
  return sha256(file as ArrayBuffer);
}

/** Keeps the digest of `saved`, a file a later save of `session` can go on from. */
export async function keepWrittenFile<T extends { bytes: Uint8Array }>(session: object, saved: T): Promise<T> {
  writtenFiles(session).add(await fileDigest(saved.bytes.buffer));
  return saved;
}

export function sameBytes(a: ArrayBuffer, b: ArrayBuffer): boolean {
  if (a === b) return true;
  if (a.byteLength !== b.byteLength) return false;
  const left = new Uint8Array(a);
  const right = new Uint8Array(b);
  for (let index = 0; index < left.length; index += 1) {
    if (left[index] !== right[index]) return false;
  }
  return true;
}
