import type { XlsxPngEngine } from '../../../packages/xlsx/src/wasm/enginePng';
import type { ResolvedPngTarget } from '../../../packages/xlsx/src/wasm/pngResolve';
import type { XlsxPngOptions } from '../../../packages/xlsx/src/wasm/pngTarget';
import { PngExportError } from '../../../shared/office-session/pngExportError';
import { fontUnavailable } from '../../../shared/office-session/pngFonts';
import type { XlsxNativeExtras } from '../../native-extras-types';

export type { XlsxPngEngine } from '../../../packages/xlsx/src/wasm/enginePng';

export const engineKind: 'wasm' | 'native' = 'native';

const UNAVAILABLE = 'png-font-unavailable: ';

type NativePngDocument = XlsxNativeExtras['members']['XlsxDocument'];

/**
 * Renders in the native engine on the calling thread; the Promise settles once
 * the PNG is encoded. Native errors pass through as they are. The native call
 * returns a fresh Uint8Array, so it is not copied again.
 */
export function renderPng(engine: XlsxPngEngine, target: ResolvedPngTarget, options: XlsxPngOptions): Promise<Uint8Array> {
  try {
    options.signal?.throwIfAborted();
    const doc = engine.doc as unknown as NativePngDocument;
    const { signal: _signal, fonts, ...native } = options;
    return Promise.resolve(doc.renderPngTarget(JSON.stringify(target), JSON.stringify(native), fonts));
  } catch (error) {
    const message = error instanceof Error ? error.message : typeof error === 'string' ? error : '';
    if (message === 'unsupported font face codec: woff2') {
      return Promise.reject(new PngExportError('font-unavailable', message));
    }
    return Promise.reject(message.startsWith(UNAVAILABLE) ? fontUnavailable(message.slice(UNAVAILABLE.length), 'sheet') : error);
  }
}

export default renderPng;
