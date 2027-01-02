// Written by scripts/message-code.ts. Do not edit.
export class MessageError extends Error {
  /** It is more than one message may hold; otherwise it does not fit. */
  large: boolean;
}
export function readDeck(message: Uint8Array): unknown;
export function readChange(message: Uint8Array): unknown;
export function readMetadata(message: Uint8Array): unknown;
export function readReceipt(message: Uint8Array): unknown;
export function readFaces(message: Uint8Array): unknown;
export function readHit(message: Uint8Array): unknown;
export function readSlide(message: Uint8Array): unknown;
export function readTimed(message: Uint8Array): unknown;
export function readKeyed(message: Uint8Array): unknown;
export function writeCommand(value: object, strict?: boolean, items?: number, letters?: number): Uint8Array<ArrayBuffer>;
