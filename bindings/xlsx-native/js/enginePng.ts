import type { XlsxPngEngine } from '../../../packages/xlsx/src/wasm/enginePng';
import type { ResolvedPngTarget } from '../../../packages/xlsx/src/wasm/pngResolve';
import type { XlsxPngOptions } from '../../../packages/xlsx/src/wasm/pngTarget';
import { PngExportError } from '@betteroffice/shared/office-session/pngExportError';
import { fontUnavailable } from '@betteroffice/shared/office-session/pngFonts';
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
export async function renderPng(engine: XlsxPngEngine, target: ResolvedPngTarget, options: XlsxPngOptions): Promise<Uint8Array> {
  options.signal?.throwIfAborted();
  const doc = engine.doc as unknown as NativePngDocument;
  const { signal: _signal, onDiagnostic, fonts, ...native } = options;
  const targetJson = JSON.stringify(target);
  const optionsJson = JSON.stringify(native);
  let report: ReturnType<NativePngDocument['renderPngTargetReport']>;
  try {
    report = doc.renderPngTargetReport(targetJson, optionsJson, fonts);
  } catch (error) {
    const message = error instanceof Error ? error.message : typeof error === 'string' ? error : '';
    if (message === 'unsupported font face codec: woff2') {
      throw new PngExportError('font-unavailable', message);
    }
    throw message.startsWith(UNAVAILABLE) ? fontUnavailable(message.slice(UNAVAILABLE.length), 'sheet') : error;
  }
  if (report.pictures.length) onDiagnostic?.({ code: 'picture-unavailable', pictures: report.pictures.map((picture) => ({ ...picture })) });
  return report.png;
}

export default renderPng;
