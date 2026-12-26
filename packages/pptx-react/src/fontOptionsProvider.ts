import type { BundledFontLoader, BundledFontScript } from '@betteroffice/fonts';
import type { FontProvider } from '@betteroffice/fonts/options';
import { hostFallbackFamily, type DefaultFontFace, type FontFaceLookup, type HostFontLookup } from '@betteroffice/shared/pptxDefaultFonts';

type Provider = Partial<FontProvider>;
export type FontOptionsFaceLoader = (
  request: FontFaceLookup, warn: (error?: Error) => void, signal: AbortSignal, retry?: () => void,
) => Promise<DefaultFontFace | null>;

const backstop: Provider = {
  resolveLastResort(_family, bold, italic) {
    const style = bold ? italic ? 'BoldItalic' : 'Bold' : italic ? 'Italic' : 'Regular';
    return async () => (await import('@betteroffice/shared/baseLatinFaces.generated')).baseLatinFaces[style].buffer as ArrayBuffer;
  },
};

export function adaptFontProvider(provider: Provider = backstop):
  (request: HostFontLookup, warn: () => void, signal: AbortSignal) => Promise<DefaultFontFace | null> {
  return async (request, warn, signal) => {
    const attempt = async (resolve: () => BundledFontLoader | undefined): Promise<ArrayBuffer | undefined> => {
      if (signal.aborted) return;
      try {
        const load = await resolve();
        if (signal.aborted) return;
        const bytes = await load?.();
        return !signal.aborted && bytes instanceof ArrayBuffer && bytes.byteLength ? bytes : undefined;
      } catch { if (!signal.aborted) warn(); }
    };
    const { family, bold, italic } = request;
    if (request.kind === 'coverage') {
      const script = request.script as BundledFontScript;
      const args: [string?] = family ? [family] : [];
      const name = hostFallbackFamily(request);
      const exact = await attempt(() => provider.resolveScriptFallback?.(script, bold, italic, ...args));
      if (exact) return { family: name, bold, italic, bytes: exact, kind: 'coverage' };
      const regular = (bold || italic) && await attempt(() => provider.resolveScriptFallback?.(script, false, false, ...args));
      return regular ? { family: name, bold: false, italic: false, bytes: regular, kind: 'coverage' } : null;
    }
    if (request.kind === 'glyph') {
      const bytes = await attempt(() => provider.resolveGlyphFallback?.(family, bold, italic, request.office));
      return bytes ? { family: hostFallbackFamily(request), bold, italic, bytes, kind: 'coverage' } : null;
    }
    if (request.kind === 'primary') {
      const bytes = await attempt(() => provider.resolve?.(family, bold, italic))
        ?? await attempt(() => provider.resolveFamily?.(family, bold, italic));
      if (bytes) return { family, bold, italic, bytes };
      const light = await attempt(() => provider.resolveLightVariant?.(family, bold, italic));
      if (light) return { family, bold, italic, bytes: light, ownWeight: true };
    }
    const bytes = await attempt(() => provider.resolveLastResort?.(family, bold, italic, 'powerpoint'));
    if (!bytes) return null;
    if (provider === backstop) return request.kind === 'last-resort'
      ? { family: 'BetterOffice Base Latin', bold, italic, bytes, kind: 'coverage' }
      : { family, bold, italic, bytes, paintFamily: 'BetterOffice Base Latin' };
    return request.kind === 'last-resort'
      ? { family: hostFallbackFamily(request), bold, italic, bytes, kind: 'coverage' }
      : { family, bold, italic, bytes };
  };
}
