const written = new WeakMap<object, Set<string>>();

/** Digests of the files saved from `session`, whose paragraphs it knows by their IDs. */
export function writtenFiles(session: object): Set<string> {
  let files = written.get(session);
  if (!files) written.set(session, files = new Set());
  return files;
}

/** Lets `session`, opened for one save, share the written files of `owner`, which stays. */
export function shareWrittenFiles(owner: object, session: object): void {
  written.set(session, writtenFiles(owner));
}

/** Undefined where the platform offers no digest, as on a page without a secure context. */
export async function fileDigest(file: ArrayBufferLike): Promise<string | undefined> {
  const digest = await globalThis.crypto?.subtle?.digest('SHA-256', new Uint8Array(file as ArrayBuffer));
  return digest && Array.from(new Uint8Array(digest), (byte) => byte.toString(16).padStart(2, '0')).join('');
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
