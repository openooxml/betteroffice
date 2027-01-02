import type { PptxDocument, PptxRenderer } from '../../packages/pptx/src/wasm/generated/pptx_wasm.js';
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
