// @betteroffice/agents declaration pptx-render.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
import { type BundledFontSource } from '@betteroffice/fonts';
import type { PresentationHandle, PptxFontFace, SlideSnapshot } from '@betteroffice/pptx';
import { type RenderedPage } from './types';
export declare function renderPptxSlide(handle: PresentationHandle, page: number, scale?: number, provider?: BundledFontSource, theme?: PptxThemeFonts): Promise<RenderedPage>;
export interface PptxFontStyle {
    family: string;
    bold: boolean;
    italic: boolean;
}
/** The Latin faces of a deck's theme fonts, for runs that name no face of their own. */
export interface PptxThemeFonts {
    major: string[];
    minor: string[];
}
/** Reads the theme's Latin faces. */
export declare function pptxThemeFonts(bytes: Uint8Array): Promise<PptxThemeFonts>;
/** Every run style the slides use, Arial first so the renderer's first face is the same for every call, at most `limit` styles. */
export declare function pptxFontFaces(slides: SlideSnapshot[], theme?: PptxThemeFonts, limit?: number): PptxFontStyle[];
/** The bundled face for each style, and the glyph coverage faces they need. */
export declare function loadPptxFonts(faces: PptxFontStyle[], provider?: BundledFontSource): Promise<{
    fonts: PptxFontFace[];
    fallbackFonts: PptxFontFace[];
}>;
