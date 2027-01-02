import type { AnchoredRange, StoryUnits } from '../../../packages/pptx/src/wasm/anchors';
import type { PptxDocument } from '../../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import type { PptxCaretAnchor } from '../../../packages/pptx/src/types';
import type { PptxNativeExtras } from '../../native-extras-types';

const ask = (doc: PptxDocument, door: 'anchorCaretJson' | 'resolveCaretAnchorJson', args: object) =>
  JSON.parse((doc as unknown as PptxNativeExtras['members']['PptxDocument'])[door](JSON.stringify(args)));

export const anchorCaret = (doc: PptxDocument, storyId: string, index: number): PptxCaretAnchor =>
  ask(doc, 'anchorCaretJson', { storyId, index });

export const resolveCaret = (doc: PptxDocument, { storyId, position }: PptxCaretAnchor): number | null =>
  ask(doc, 'resolveCaretAnchorJson', { storyId, position });

export const anchorRange = (doc: PptxDocument, storyId: string, from: number, to: number, seen?: string): AnchoredRange =>
  ask(doc, 'anchorCaretJson', { storyId, index: from, to, seen });

export const resolveRange = (doc: PptxDocument, range: AnchoredRange, within?: readonly [number, number]): [number, number] | null =>
  ask(doc, 'resolveCaretAnchorJson', { ...range, within });

export const anchorUnits = (doc: PptxDocument, storyId: string): StoryUnits | null =>
  ask(doc, 'anchorCaretJson', { storyId, index: 0, units: true });

export const resolveUnits = (doc: PptxDocument, units: StoryUnits, places: readonly (number | null)[]): (number | null)[] =>
  ask(doc, 'resolveCaretAnchorJson', { ...units, places });
