import { canvasPngAvailable, canvasUnavailable, displayListToPng, sheetFontRequests } from '../render/png';
import { pngDisplayList, type ResolvedPngTarget } from './pngResolve';
import type { XlsxPngOptions } from './pngTarget';

/** What an engine needs to draw one PNG. The workbook handle builds it; each engine reads what it uses. */
export interface XlsxPngEngine {
  reportedFontCdnErrors?: Set<Error>;
  mediaBytes?: (assetId: string) => Uint8Array;
  /** Runs `read` with `sheet` active and puts the previous sheet back. */
  onSheet<T>(sheet: number, read: () => T): T;
  /** The engine document: `pngDisplayListJson` and `rangePngDisplayListJson`. */
  doc: {
    pngDisplayListJson(viewportJson: string): string;
    rangePngDisplayListJson(argsJson: string): string;
  };
}

/** Which engine this module draws with; the native package swaps in its own. */
export const engineKind: 'wasm' | 'native' = 'wasm';

let defaultFaces: typeof import('./enginePngFonts') | undefined;

/**
 * Draws a resolved target through the canvas. Without `fonts` it paints with the bundled faces the native engine
 * draws the sheet's fonts with, loaded on first use.
 */
export async function renderPng(engine: XlsxPngEngine, target: ResolvedPngTarget, options: XlsxPngOptions): Promise<Uint8Array> {
  if (!canvasPngAvailable()) throw canvasUnavailable();
  const { list, ...size } = pngDisplayList(engine, target, options);
  const { signal, onDiagnostic } = options;
  if (options.fonts !== undefined) return displayListToPng(list, { ...size, signal, onDiagnostic, fonts: options.fonts }, engine.mediaBytes);
  defaultFaces ??= await import('./enginePngFonts');
  const { faces, fallbacks } = await defaultFaces.defaultSheetFaces(sheetFontRequests(list), signal, engine.reportedFontCdnErrors);
  return displayListToPng(list, { ...size, signal, onDiagnostic, fonts: faces, fallbacks }, engine.mediaBytes);
}

export default renderPng;
