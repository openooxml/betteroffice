import type { BundledFontLoader, BundledFontSource } from './provider';

/** A face to warm, named the way the document names it (`Calibri`, `Times New Roman`) or as a bundled family (`Carlito`). */
export interface WarmUpFontRequest {
  family: string;
  bold?: boolean;
  italic?: boolean;
}

export interface WarmUpOptions {
  /**
   * Faces to warm. Defaults to the regular weights of the four families a Word document inherits from
   * the default theme, which is what an unstyled document asks for first.
   */
  families?: readonly WarmUpFontRequest[];
  /** Reject on the first failure instead of collecting them. Defaults to `false`. */
  strict?: boolean;
}

export interface WarmUpResult {
  /** Faces the provider now holds in cache: the wait a later open would otherwise pay. */
  loaded: number;
  /** Families the provider has no bundled face for; the engine will substitute at render time. */
  missing: string[];
  failed: { family: string; bold: boolean; italic: boolean; error: unknown }[];
}

const OFFICE_DEFAULT_FAMILIES: readonly WarmUpFontRequest[] = [
  { family: 'Calibri' },
  { family: 'Cambria' },
  { family: 'Arial' },
  { family: 'Times New Roman' },
];

/**
 * Starts loading a bundled provider's faces before anything asks for them.
 *
 * The provider resolves faces lazily, and a document only asks for them once it has been parsed and
 * laid out — on a cold open that is most of the way through the load, so the faces are the last bytes
 * on the wire and first paint waits for them. Calling this as soon as the provider exists moves that
 * fetch to the start, overlapped with the engine's boot.
 *
 * It goes through the provider itself rather than fetching the pack files directly, so the bytes land
 * in exactly the caches the renderer reads: an HTTP-cache warm-up is not reused by the loader (see
 * #3244), while this one cannot miss.
 *
 * Failures are collected, not thrown: a host warming a document it has not opened yet must not fail on
 * a font it may never need. Pass `strict` to surface the first one.
 */
export async function warmUpBundledFonts(
  source: BundledFontSource,
  options: WarmUpOptions = {},
): Promise<WarmUpResult> {
  const requests = options.families ?? OFFICE_DEFAULT_FAMILIES;
  const seen = new Set<BundledFontLoader>();
  const result: WarmUpResult = { loaded: 0, missing: [], failed: [] };

  for (const request of requests) {
    const bold = request.bold === true;
    const italic = request.italic === true;
    // `resolve` maps a document family to its metric-compatible bundled face; `resolveFamily` covers
    // hosts that name the bundled family directly.
    const loader = source.resolve(request.family, bold, italic)
      ?? source.resolveFamily(request.family, bold, italic);
    if (loader === undefined) {
      result.missing.push(request.family);
      continue;
    }
    // Last-resort faces are only correct after a primary face has failed, and several families
    // resolve to one face, so each loader is loaded once.
    if (loader.onlyIfPrimaryFails === true || seen.has(loader)) continue;
    seen.add(loader);
    try {
      await loader();
      result.loaded += 1;
    } catch (error) {
      if (options.strict === true) throw error;
      result.failed.push({ family: request.family, bold, italic, error });
    }
  }

  return result;
}
