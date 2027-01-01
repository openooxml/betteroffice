import type { BundledFontProvider } from '@betteroffice/docx/layout';

const baseLatinLoaders = (['Regular', 'Bold', 'Italic', 'BoldItalic'] as const).map(style => async () => {
  const { baseLatinFaces } = await import('../../../../../../shared/baseLatinFaces.generated');
  return new Uint8Array(baseLatinFaces[style]).buffer;
});

export const baseLatinLoader = (bold: boolean, italic: boolean) => baseLatinLoaders[Number(bold) + 2 * Number(italic)]!;

export const backstopProvider = Object.freeze<BundledFontProvider>({
  resolve: () => undefined,
  resolveFamily: () => undefined,
  resolveScriptFallback: () => undefined,
  resolveGlyphFallback: () => undefined,
  resolveLastResort: (_family, bold, italic) => baseLatinLoader(bold, italic),
  resolveBaseLatin: baseLatinLoader,
  isGeneralFallback: () => true,
});
