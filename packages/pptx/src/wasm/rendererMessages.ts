// What the renderer answers as Hyperfly messages. rendererMessages.json is written by the test of
// crates/pptx-engine/src/messages.rs from the Rust types.
import type { RequestedFontFace } from '../../../../shared/pptxDefaultFonts';
import type { HitTestResult } from '../types';
import type { PptxDocument, PptxRenderer } from './generated/pptx_wasm.js';
import { answerReader } from './messages';
import schemas from './rendererMessages.json';

const faces = answerReader<RequestedFontFace[]>(schemas.faces);
const hit = answerReader<HitTestResult | null>(schemas.hit);

export const requestedFontFaces = (renderer: PptxRenderer, doc: PptxDocument, slideId?: string): RequestedFontFace[] =>
  faces(renderer.requestedFontFacesMessage(doc, slideId));

/** What lies at a point of the slide laid out last. */
export const hitTest = (renderer: PptxRenderer, x: number, y: number): HitTestResult | null =>
  hit(renderer.hitTestMessage(x, y));

export const hitTestSlide = (renderer: PptxRenderer, doc: PptxDocument, slideId: string, x: number, y: number): HitTestResult | null =>
  hit(renderer.hitTestSlideMessage(doc, slideId, x, y));
