import type { FontPackDiagnostic } from '@betteroffice/shared/fontPackDiagnostics';
import { importFonts } from '@betteroffice/shared/office-session/fontModules';
export {
  default,
  decodeFontFace,
  decodeTiffPng,
  exportPptxMarkdownJson,
  exportPptxStructuredJson,
  parsePptxJson,
  parsePptxJsonWithoutMedia,
  PptxDocument,
  PptxRenderer,
  renderPptxMarkdownJson,
  rendererVersion,
} from './generated/pptx_wasm.js';
export type { InitInput } from './generated/pptx_wasm.js';
export {
  exportSlide, hitTest, hitTestSlide, layoutProposalSlide, layoutSlide, layoutSlideProfiled, layoutSlideToSend, previewShapeRect, requestedFontFaces,
  snapshotWithLayoutKeys,
} from './rendererMessages';
export { anchorCaret, anchorRange, anchorUnits, resolveCaret, resolveRange, resolveUnits } from './anchors';
export { deckSnapshot, publishChange, sessionMetadata, slideSnapshot } from './deckMessages';
export { applyUpdate, runCommand, runProfiledCommand } from './editMessages';

/** Which engine this build links; the native package builds these sources with its own engine module. */
export const engineKind: 'wasm' | 'native' = 'wasm';

/** The metafile SVG converter's bindings, imported only when a session needs them. */
export function metafileSvgBindings(): Promise<typeof import('./generated/metafile_svg_wasm')> {
  return import('./generated/metafile_svg_wasm');
}

/** The installed font add-on packages that cannot be used, and why; their faces are substituted. */
export async function fontPackDiagnostics(): Promise<FontPackDiagnostic[]> {
  return (await importFonts()).checkFontPacks();
}
