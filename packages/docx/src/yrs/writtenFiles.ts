const written = new WeakMap<object, Set<string>>();

/** Digests of the files saved from `session`, whose paragraphs it knows by their IDs. */
export function writtenFiles(session: object): Set<string> {
  let files = written.get(session);
  if (!files) written.set(session, files = new Set());
  return files;
}

/** Undefined where the platform offers no digest, as on a page without a secure context. */
export async function fileDigest(file: ArrayBufferLike): Promise<string | undefined> {
  const digest = await globalThis.crypto?.subtle?.digest('SHA-256', new Uint8Array(file as ArrayBuffer));
  return digest && Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

/** Keeps the digest of `saved`, a file a later save of `session` can go on from. */
export async function keepWrittenFile<T extends { bytes: Uint8Array }>(session: object, saved: T): Promise<T> {
  const digest = await fileDigest(saved.bytes.buffer);
  if (digest) writtenFiles(session).add(digest);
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
