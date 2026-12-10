import { BUNDLED_FONTS, loadBundledFontBytes, type FontDecoder } from '@betteroffice/fonts';
import type { PptxFontFace } from '@betteroffice/pptx';
import { preparePresentationFontDecoder } from '@betteroffice/pptx/worker';
import type { BundledFontPolicy } from '../../../shared/pptxDefaultFonts';
import { fontPolicyAllowsFace } from '../../../shared/pptxBundledFontPolicy';
import type { PptxBundledFont } from './bundledFonts';
import { untilAborted } from './fontOptionsFaces';

const PRELOAD_CONCURRENCY = 6;

/** Prepares the session worker for `file` and loads the bundled faces with its decoder, keeping input order. */
export function loadBundledFonts(file: Uint8Array, fonts: readonly (PptxFontFace | PptxBundledFont)[], warn: () => void,
  options: { defaultFonts?: boolean; activeSlideIndex?: number; slicedFonts?: boolean } = {}) {
  const prepared = preparePresentationFontDecoder(file, options);
  const { decoder } = prepared;
  const loaded = Promise.all(fonts.map(async (font): Promise<PptxFontFace | undefined> => {
    if (!('face' in font)) return font;
    try {
      const bytes = await loadBundledFontBytes(font.face, { baseUrl: font.baseUrl }, { decoder });
      return { family: font.face.metricCompatWith ?? font.face.family, bold: font.face.weight === 700,
        italic: font.face.style === 'italic', bytes: new Uint8Array(bytes) };
    } catch {
      warn();
      return undefined;
    }
  }));
  return {
    fonts: loaded.then((list) => list.filter((font): font is PptxFontFace => font !== undefined)),
    release: () => prepared.release(),
  };
}

export async function warmBundledFonts(file: Uint8Array | ArrayBuffer, policy: BundledFontPolicy, signal: AbortSignal) {
  const faces = BUNDLED_FONTS.filter((face) => fontPolicyAllowsFace(policy, face));
  if (!faces.length) return;
  signal.throwIfAborted();
  const prepared = preparePresentationFontDecoder(file, { defaultFonts: false });
  const families = new Map<string, { decoder: FontDecoder; left: number }>();
  for (const { family } of faces) {
    const group = families.get(family);
    if (group) group.left += 1;
    else families.set(family, { decoder: (bytes, options) => prepared.decoder(bytes, options), left: 1 });
  }
  try {
    const load = async () => {
      for (let face = faces.pop(); face && !signal.aborted; face = faces.pop()) {
        const group = families.get(face.family)!;
        try {
          await loadBundledFontBytes(face, { baseUrl: policy.baseUrl }, { decoder: group.decoder, strict: true });
        } finally {
          if (--group.left === 0) families.delete(face.family);
        }
      }
    };
    await untilAborted(Promise.all(Array.from({ length: PRELOAD_CONCURRENCY }, load)), signal);
  } finally { prepared.release(); }
}
