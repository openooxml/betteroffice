// What the renderer answers as Hyperfly messages. rendererMessages.json is written by the test of
// crates/pptx-engine/src/messages.rs from the Rust types.
import type { RequestedFontFace } from '../../../../shared/pptxDefaultFonts';
import type { DeckSnapshot, HitTestResult, LayoutProfile, ProfiledLayout, SlideDisplayList } from '../types';
import { readDeck } from './deckMessages';
import type { PptxDocument, PptxRenderer, ShapeRectPreviewRequest } from './generated/pptx_wasm.js';
import type { SentSlide } from './sentSlide';
import { readFaces, readHit, readKeyed, readSlide, readTimed } from './messageCode.js';

const faces = readFaces as (message: Uint8Array) => RequestedFontFace[];
const hit = readHit as (message: Uint8Array) => HitTestResult | null;
const slide = readSlide as (message: Uint8Array) => SlideDisplayList;
const keyed = readKeyed as (message: Uint8Array) => { snapshot: Uint8Array; keys: Record<string, string> };
const timed = readTimed as (message: Uint8Array) => { slide: Uint8Array; profile: LayoutProfile };

export const requestedFontFaces = (renderer: PptxRenderer, doc: PptxDocument, slideId?: string): RequestedFontFace[] =>
  faces(renderer.requestedFontFacesMessage(doc, slideId));

/** What lies at a point of the slide laid out last. */
export const hitTest = (renderer: PptxRenderer, x: number, y: number): HitTestResult | null =>
  hit(renderer.hitTestMessage(x, y));

export const hitTestSlide = (renderer: PptxRenderer, doc: PptxDocument, slideId: string, x: number, y: number): HitTestResult | null =>
  hit(renderer.hitTestSlideMessage(doc, slideId, x, y));

export const layoutSlide = (renderer: PptxRenderer, doc: PptxDocument, index: number): SlideDisplayList =>
  slide(renderer.layoutSlideMessage(doc, index));

export function layoutSlideToSend(renderer: PptxRenderer, doc: PptxDocument, index: number): SentSlide {
  const sent = renderer.layoutSlideMessage(doc, index) as Uint8Array<ArrayBuffer>;
  return { sent, pictures: renderer.shownPictures() };
}

const OBJECT = '{'.charCodeAt(0);

/** Reads a slide that either engine sent: the native one sends JSON text. */
export function readSentSlide(sent: ArrayBuffer): SlideDisplayList {
  const bytes = new Uint8Array(sent);
  return bytes[0] === OBJECT ? JSON.parse(new TextDecoder().decode(bytes)) as SlideDisplayList : slide(bytes);
}

/** `layoutSlide` for an export: hit testing keeps the slide it had. */
export const exportSlide = (renderer: PptxRenderer, doc: PptxDocument, index: number): SlideDisplayList =>
  slide(renderer.exportSlideMessage(doc, index));

export const layoutSlideProfiled = (renderer: PptxRenderer, doc: PptxDocument, index: number): ProfiledLayout => {
  const { slide: layout, profile } = timed(renderer.layoutSlideProfiledMessage(doc, index));
  return { layout: slide(layout), profile };
};

export const layoutProposalSlide = (renderer: PptxRenderer, doc: PptxDocument, id: string, index: number): SlideDisplayList =>
  slide(renderer.layoutProposalSlideMessage(doc, id, index));

export const previewShapeRect = (renderer: PptxRenderer, doc: PptxDocument, request: ShapeRectPreviewRequest): SlideDisplayList =>
  slide(renderer.previewShapeRectMessage(doc, request));

/** The deck, and the key of each slide's layout by the slide's id. */
export const snapshotWithLayoutKeys = (renderer: PptxRenderer, doc: PptxDocument): { snapshot: DeckSnapshot; keys: Record<string, string> } => {
  const { snapshot, keys } = keyed(renderer.snapshotWithLayoutKeysMessage(doc));
  return { snapshot: readDeck(snapshot), keys };
};
