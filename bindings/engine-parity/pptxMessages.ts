import type { PptxDocument, PptxRenderer, ShapeRectPreviewRequest } from '../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import * as byMessage from '../../packages/pptx/src/wasm/rendererMessages';
import * as byText from '../pptx-native/js/renderer';

const answers = (renderer: object) => ('hitTestMessage' in renderer ? byMessage : byText);

/** What the engine of `renderer` answers, in the form it has; as text it shows the order of the fields too. */
export const hitTest = (renderer: object, x: number, y: number): string =>
  JSON.stringify(answers(renderer).hitTest(renderer as PptxRenderer, x, y));

export const hitTestSlide = (renderer: object, doc: object, slideId: string, x: number, y: number): string =>
  JSON.stringify(answers(renderer).hitTestSlide(renderer as PptxRenderer, doc as PptxDocument, slideId, x, y));

export const requestedFontFaces = (renderer: object, doc: object, slideId?: string): string =>
  JSON.stringify(answers(renderer).requestedFontFaces(renderer as PptxRenderer, doc as PptxDocument, slideId));

export const layoutSlide = (renderer: object, doc: object, index: number): string =>
  JSON.stringify(answers(renderer).layoutSlide(renderer as PptxRenderer, doc as PptxDocument, index));

export const exportSlide = (renderer: object, doc: object, index: number): string =>
  JSON.stringify(answers(renderer).exportSlide(renderer as PptxRenderer, doc as PptxDocument, index));

export const layoutProposalSlide = (renderer: object, doc: object, id: string, index: number): string =>
  JSON.stringify(answers(renderer).layoutProposalSlide(renderer as PptxRenderer, doc as PptxDocument, id, index));

export const previewShapeRect = (renderer: object, doc: object, request: ShapeRectPreviewRequest): string =>
  JSON.stringify(answers(renderer).previewShapeRect(renderer as PptxRenderer, doc as PptxDocument, request));

/** The slide as another thread reads it, and the names of its pictures. */
export const layoutSlideToSend = (renderer: object, doc: object, index: number): string => {
  const { sent, pictures } = answers(renderer).layoutSlideToSend(renderer as PptxRenderer, doc as PptxDocument, index);
  return JSON.stringify([byMessage.readSentSlide(sent.buffer), pictures]);
};

export const snapshotWithLayoutKeys = (renderer: object, doc: object): string =>
  JSON.stringify(answers(renderer).snapshotWithLayoutKeys(renderer as PptxRenderer, doc as PptxDocument));
