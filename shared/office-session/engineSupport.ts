/** A module of one function that takes a reference and returns a vector, as the engines do. */
const ENGINE_FEATURES = new Uint8Array([
  0, 97, 115, 109, 1, 0, 0, 0, 1, 6, 1, 96, 1, 111, 1, 123, 3, 2, 1, 0,
  10, 10, 1, 8, 0, 65, 0, 253, 15, 253, 98, 11,
]);

/** Whether this browser has WebAssembly but lacks a feature the engines are built with. */
export function browserTooOld(): boolean {
  return globalThis.WebAssembly?.validate?.(ENGINE_FEATURES) === false;
}

/** `error` as an engine's start gives it, or one that names the browsers the editors need. */
export function engineStartError(error: unknown): unknown {
  if (!browserTooOld() || !(error instanceof WebAssembly.CompileError)) return error;
  return new Error(
    'This browser is too old for the document engine. It needs Safari 16.4, Chrome or Edge 101, Firefox 125 or newer.',
    { cause: error }
  );
}
