import type { ChangeParts } from '../../../packages/pptx/src/session/commandChange';
import type { DeckSnapshot } from '../../../packages/pptx/src/types';
import type { PptxDocument } from '../../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import type { PresentationMetadata } from '../../../packages/pptx/src/wasm/loader';
import type { PptxNativeExtras } from '../../native-extras-types';

const native = (doc: PptxDocument) => doc as unknown as PptxNativeExtras['members']['PptxDocument'];

export const deckSnapshot = (doc: PptxDocument): DeckSnapshot => JSON.parse(native(doc).snapshotJson());

export const slideSnapshot = (doc: PptxDocument, slideId: string): DeckSnapshot => JSON.parse(native(doc).changeSnapshotJson(slideId));

export const publishChange = (doc: PptxDocument): ChangeParts => {
  const [head, deck, ...slides] = native(doc).changeSnapshotJson().split('\n');
  return { ...JSON.parse(head!), parts: [deck!, ...slides.map((slide) => `{"slides":[${slide}]}`)] };
};

export const sessionMetadata = (doc: PptxDocument): PresentationMetadata => JSON.parse(native(doc).sessionMetadataJson());
