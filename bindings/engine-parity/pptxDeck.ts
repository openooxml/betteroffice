import type { PptxDocument } from '../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import { readPart } from '../../packages/pptx/src/session/commandChange';
import * as byMessage from '../../packages/pptx/src/wasm/deckMessages';
import * as byText from '../pptx-native/js/deck';

const answers = (doc: object) => ('snapshotMessage' in doc ? byMessage : byText);

/** What the engine of `doc` answers, in the form it has; as text it shows the order of the fields too. */
export const deckSnapshot = (doc: object): string => JSON.stringify(answers(doc).deckSnapshot(doc as PptxDocument));

export const slideSnapshot = (doc: object, slideId: string): string => JSON.stringify(answers(doc).slideSnapshot(doc as PptxDocument, slideId));

export const publishChange = (doc: object): string => {
  const { parts, ...head } = answers(doc).publishChange(doc as PptxDocument);
  const [deck, ...slides] = parts.map(readPart);
  return JSON.stringify({ ...head, deck, slides: slides.map((part) => part.slides[0]) });
};

export const sessionMetadata = (doc: object): string => JSON.stringify(answers(doc).sessionMetadata(doc as PptxDocument));
