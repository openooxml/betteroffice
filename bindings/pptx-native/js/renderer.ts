import type { RequestedFontFace } from '../../../shared/pptxDefaultFonts';
import type { HitTestResult } from '../../../packages/pptx/src/types';
import type { PptxDocument, PptxRenderer } from '../../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import type { PptxNativeExtras } from '../../native-extras-types';

const native = (renderer: PptxRenderer) => renderer as unknown as PptxNativeExtras['members']['PptxRenderer'];

export const requestedFontFaces = (renderer: PptxRenderer, doc: PptxDocument, slideId?: string): RequestedFontFace[] =>
  (JSON.parse(native(renderer).requestedFontFacesJson(doc, slideId)) as { faces: RequestedFontFace[] }).faces;

export const hitTest = (renderer: PptxRenderer, x: number, y: number): HitTestResult | null =>
  JSON.parse(native(renderer).hitTestJson(x, y)) as HitTestResult | null;

export const hitTestSlide = (renderer: PptxRenderer, doc: PptxDocument, slideId: string, x: number, y: number): HitTestResult | null =>
  JSON.parse(native(renderer).hitTestSlideJson(doc, slideId, x, y)) as HitTestResult | null;
