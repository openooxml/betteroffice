// Places in a text that later edits, undo and remote updates move, as plain values of the engine.
import { messageRefusal, type MessageNode } from '../../../../shared/messageRefusal';
import type { PptxCaretAnchor } from '../types';
import type { PptxDocument } from './generated/pptx_wasm.js';

/** A range by its first and its last unit, and the state of the document it was made in. */
export type AnchoredRange = { storyId: string; first: string; last: string; seen: string };
/** The units of a story by their ids, in the form its engine has. */
export type StoryUnits = { storyId: string; units: unknown };

const TEXT: MessageNode = { kind: 'string' };
const args = (fields: Record<string, MessageNode>): MessageNode =>
  ({ kind: 'struct', fields: Object.entries(fields).map(([name, type]) => ({ name, type })) });
const PLACE: MessageNode = { kind: 'int', min: 0, max: 2 ** 32 - 1 };
const CARET = args({ storyId: TEXT, index: PLACE });
const RANGE = args({ storyId: TEXT, from: PLACE, to: PLACE });
const ANCHOR = args({ storyId: TEXT, position: TEXT });

/** The engine takes its arguments as they come, so what is no text or no offset is refused here. */
function refuse(schema: MessageNode, given: object): void {
  const refusal = messageRefusal(schema, given);
  if (refusal) throw refusal;
}
const isText = (value: unknown) => typeof value === 'string' && !/[\ud800-\udfff]/.test(value);

export function anchorCaret(doc: PptxDocument, storyId: string, index: number): PptxCaretAnchor {
  if (!isText(storyId) || index >>> 0 !== index) refuse(CARET, { storyId, index });
  return { storyId, position: doc.anchorCaret(storyId, index) };
}

/** Null once the story is gone. */
export function resolveCaret(doc: PptxDocument, { storyId, position }: PptxCaretAnchor): number | null {
  if (!isText(storyId) || !isText(position)) refuse(ANCHOR, { storyId, position });
  return doc.resolveCaret(storyId, position) ?? null;
}

/** With `seen` a range that is anchored anew keeps the state it was first made in. */
export function anchorRange(doc: PptxDocument, storyId: string, from: number, to: number, seen?: string): AnchoredRange {
  if (!isText(storyId) || from >>> 0 !== from || to >>> 0 !== to) refuse(RANGE, { storyId, from, to });
  const [first, last, state] = doc.anchorRange(storyId, from, to, seen) as [string, string, string];
  return { storyId, first, last, seen: state };
}

/** The ends meet where nothing of the range is left; `within` are the two places it was made from, as they stand now. */
export function resolveRange(
  doc: PptxDocument, { storyId, first, last, seen }: AnchoredRange, within?: readonly [number, number]
): [number, number] | null {
  const range = doc.resolveRange(storyId, first, last, seen, within && Uint32Array.from(within));
  return range ? [range[0]!, range[1]!] : null;
}

/** Null for a text that is too long. */
export function anchorUnits(doc: PptxDocument, storyId: string): StoryUnits | null {
  const units = doc.anchorUnits(storyId);
  return units ? { storyId, units } : null;
}

/** Where each of these units stands, and null for one that is gone. */
export function resolveUnits(doc: PptxDocument, { storyId, units }: StoryUnits, places: readonly (number | null)[]): (number | null)[] {
  const found = doc.resolveUnits(storyId, units as Float64Array, Float64Array.from(places, (place) => place ?? -1));
  return Array.from(found, (place) => (place < 0 ? null : place));
}
