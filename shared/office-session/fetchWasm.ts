/** The pause before a failed engine download is tried again. */
export const WASM_RETRY_MS = 500;

/**
 * Downloads and compiles a wasm module. When the request fails or the body breaks off, it tries
 * once more after a pause; an HTTP error or an invalid module is final.
 */
export async function fetchWasm(
  input: RequestInfo | URL, compile: (response: Response) => Promise<WebAssembly.Module>
): Promise<WebAssembly.Module> {
  const address = typeof input === 'object' && 'url' in input ? input.url : String(input);
  for (let retry = !address.startsWith('file:'); ; retry = false) {
    let response: Response | undefined;
    try {
      response = await fetch(input);
      return await compile(response);
    } catch (error) {
      // Firefox reports a body that breaks off while it compiles as an AbortError.
      const lost = error instanceof TypeError || (response && (error as Error | null)?.name === 'AbortError');
      if (!retry || !lost || response?.ok === false) throw error;
    }
    await new Promise((resolve) => setTimeout(resolve, WASM_RETRY_MS));
  }
}
