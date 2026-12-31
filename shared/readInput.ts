// Bytes from another window or realm fail `instanceof`, so their tag decides.
const tag = (input: unknown) => Object.prototype.toString.call(input);

function byteView(input: unknown): Uint8Array | undefined {
  if (input instanceof Uint8Array) return input;
  if (ArrayBuffer.isView(input)) return tag(input) === '[object Uint8Array]' ? input as Uint8Array : undefined;
  return tag(input) === '[object ArrayBuffer]' ? new Uint8Array(input as ArrayBuffer) : undefined;
}

export async function readInput(input: ArrayBuffer | Uint8Array | Blob): Promise<ArrayBuffer> {
  if (input instanceof ArrayBuffer) return input;
  const bytes = byteView(input);
  if (bytes) {
    const copy = new ArrayBuffer(bytes.byteLength);
    new Uint8Array(copy).set(bytes);
    return copy;
  }
  if (typeof (input as Blob)?.arrayBuffer === 'function') return (input as Blob).arrayBuffer();
  throw new TypeError(`Unsupported DocxInput type: ${typeof input}`);
}
