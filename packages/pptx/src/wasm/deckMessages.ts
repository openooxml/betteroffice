// The deck as Hyperfly messages. deckMessages.json is written by the test of
// crates/pptx-edit/src/engine/messages.rs from the Rust types.
import type { ChangeHead, ChangeParts } from '../session/commandChange';
import type { DeckSnapshot } from '../types';
import type { PptxDocument } from './generated/pptx_wasm.js';
import type { PresentationMetadata } from './loader';
import * as read from './messageCode.js';

/** Reads a whole deck, or one with a single slide. */
export const readDeck = read.readDeck as (message: Uint8Array) => DeckSnapshot;
const change = read.readChange as (message: Uint8Array) => { head: ChangeHead; parts: Uint8Array[] };
const metadata = read.readMetadata as (message: Uint8Array) => PresentationMetadata;

export const deckSnapshot = (doc: PptxDocument): DeckSnapshot => readDeck(doc.snapshotMessage());

/** The deck with only this slide, when it shows it; new pictures come without their data. */
export const slideSnapshot = (doc: PptxDocument, slideId: string): DeckSnapshot => readDeck(doc.slideSnapshotMessage(slideId));

/** The deck as a change to the one this was asked for last. */
export const publishChange = (doc: PptxDocument): ChangeParts => {
  const { head, parts } = change(doc.changeMessage());
  return { ...head, parts };
};

export const sessionMetadata = (doc: PptxDocument): PresentationMetadata => metadata(doc.sessionMetadataMessage());
