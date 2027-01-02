import type { RequestedFontFace } from '../../../shared/pptxDefaultFonts';
import type { DeckSnapshot, HitTestResult, ProfiledLayout, SlideDisplayList } from '../../../packages/pptx/src/types';
import type { PptxDocument, PptxRenderer, ShapeRectPreviewRequest } from '../../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import { frameAssetIds } from '../../../packages/pptx/src/session/frame';
import type { SentSlide } from '../../../packages/pptx/src/wasm/sentSlide';
import type { PptxNativeExtras } from '../../native-extras-types';

const native = (renderer: PptxRenderer) => renderer as unknown as PptxNativeExtras['members']['PptxRenderer'];

export const requestedFontFaces = (renderer: PptxRenderer, doc: PptxDocument, slideId?: string): RequestedFontFace[] =>
  (JSON.parse(native(renderer).requestedFontFacesJson(doc, slideId)) as { faces: RequestedFontFace[] }).faces;

export const hitTest = (renderer: PptxRenderer, x: number, y: number): HitTestResult | null =>
  JSON.parse(native(renderer).hitTestJson(x, y)) as HitTestResult | null;

export const hitTestSlide = (renderer: PptxRenderer, doc: PptxDocument, slideId: string, x: number, y: number): HitTestResult | null =>
  JSON.parse(native(renderer).hitTestSlideJson(doc, slideId, x, y)) as HitTestResult | null;

export const layoutSlide = (renderer: PptxRenderer, doc: PptxDocument, index: number): SlideDisplayList =>
  JSON.parse(native(renderer).layoutSlideJson(doc, index)) as SlideDisplayList;

export function layoutSlideToSend(renderer: PptxRenderer, doc: PptxDocument, index: number): SentSlide {
  const json = native(renderer).layoutSlideJson(doc, index);
  return { sent: new TextEncoder().encode(json), pictures: [...frameAssetIds(JSON.parse(json) as SlideDisplayList)] };
}

export const exportSlide = (renderer: PptxRenderer, doc: PptxDocument, index: number): SlideDisplayList =>
  JSON.parse(native(renderer).exportSlideJson(doc, index)) as SlideDisplayList;

export const layoutSlideProfiled = (renderer: PptxRenderer, doc: PptxDocument, index: number): ProfiledLayout =>
  JSON.parse(native(renderer).layoutSlideProfiledJson(doc, index)) as ProfiledLayout;

export const layoutProposalSlide = (renderer: PptxRenderer, doc: PptxDocument, id: string, index: number): SlideDisplayList =>
  JSON.parse(native(renderer).layoutProposalSlideJson(doc, id, index)) as SlideDisplayList;

export const previewShapeRect = (renderer: PptxRenderer, doc: PptxDocument, request: ShapeRectPreviewRequest): SlideDisplayList =>
  JSON.parse(native(renderer).previewShapeRectJson(doc, request)) as SlideDisplayList;

export const snapshotWithLayoutKeys = (renderer: PptxRenderer, doc: PptxDocument): { snapshot: DeckSnapshot; keys: Record<string, string> } =>
  JSON.parse(native(renderer).snapshotWithLayoutKeysJson(doc));
